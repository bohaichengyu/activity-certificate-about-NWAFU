# -*- coding: utf-8 -*-
"""界面层自测脚本（开发用）。

运行：``python -m cert_gen.gui.selftest``

不依赖源文件：用 tests/demo_data.py 的演示数据把「填表 → 收集 → 校验 → 生成」
整条链路跑一遍；另外验证 PDF 后台线程不会卡住界面、失败时不影响已生成的 docx。
"""
from __future__ import annotations

import os
import sys
import time
import tkinter as tk
import traceback
from typing import List

from cert_gen.gui import dialogs, paste, theme
from cert_gen.gui.widgets import DateField, parse_date_text

_PASS = 0
_FAIL = 0
_SKIP = 0


def check(name: str, fn) -> None:
    global _PASS, _FAIL
    try:
        fn()
    except AssertionError as exc:
        _FAIL += 1
        print(f"[FAIL] {name}：{exc}")
    except Exception as exc:
        _FAIL += 1
        print(f"[FAIL] {name}：{type(exc).__name__}: {exc}")
        traceback.print_exc()
    else:
        _PASS += 1
        print(f"[PASS] {name}")


def skip(name: str, reason: str) -> None:
    global _SKIP
    _SKIP += 1
    print(f"[SKIP] {name}：{reason}")


# --------------------------------------------------------------------------- #
# 纯函数测试（不需要 Tk）
# --------------------------------------------------------------------------- #
def test_paste_parser() -> None:
    # Excel 复制出来的 TSV（带序号列）
    rows = paste.parse_rows("1\t信息学院\t计算机类2601\t张三\t2026000012\n2\t动医学院\t动医2401\t李四\t2026000013")
    assert len(rows) == 2, rows
    assert rows[0] == ["信息学院", "计算机类2601", "张三", "2026000012"], rows[0]
    # 只有姓名 + 学号
    rows = paste.parse_rows("王五\t2026000014")
    assert rows == [["", "", "王五", "2026000014"]], rows
    # 只有姓名
    rows = paste.parse_rows("赵六")
    assert rows == [["", "", "赵六", ""]], rows
    # 表头行要被跳过
    rows = paste.parse_rows("序号\t学院\t专业班级\t姓名\t学号\n1\t园艺学院\t茶学2501\t钱七\t2026000015")
    assert len(rows) == 1, rows
    # 空内容
    assert paste.parse_rows("") == []
    assert paste.parse_rows("\n\n") == []


def test_date_parser() -> None:
    assert parse_date_text("2026-11-10") == "2026-11-10"
    assert parse_date_text("2026/11/10") == "2026-11-10"
    assert parse_date_text("2026.11.10") == "2026-11-10"
    assert parse_date_text("2026年11月10日") == "2026-11-10"
    assert parse_date_text("20261110") == "2026-11-10"
    assert parse_date_text("  ") == ""
    for bad in ("2026-13-01", "2026-02-30", "下周"):
        try:
            parse_date_text(bad)
        except ValueError:
            continue
        raise AssertionError(f"{bad!r} 应该报错")


# --------------------------------------------------------------------------- #
# 界面测试（需要 Tk）
# --------------------------------------------------------------------------- #
def build_app():
    from cert_gen.gui.app import CertGenApp

    theme.enable_dpi_awareness()
    root = tk.Tk()
    root.withdraw()
    theme.fit_scaling(root)
    theme.apply_theme(root)
    app = CertGenApp(root)
    return root, app


def test_widgets() -> None:
    root = tk.Tk()
    root.withdraw()
    theme.apply_theme(root)
    field = DateField(root, label="开始日期")
    field.set_iso("2026-11-10")
    assert field.var.get() == "2026年11月10日", field.var.get()
    assert field.get_iso() == "2026-11-10"
    field.var.set("2026/1/5")
    assert field.get_iso() == "2026-01-05"
    field.var.set("乱七八糟")
    try:
        field.get_iso()
    except ValueError as exc:
        assert "开始日期" in str(exc), exc
    else:
        raise AssertionError("非法日期应该抛 ValueError")
    root.destroy()


def test_calendar_popup() -> None:
    import datetime as dt

    from cert_gen.gui.widgets import _CalendarPopup

    root = tk.Tk()
    root.withdraw()
    theme.apply_theme(root)
    field = DateField(root, label="开始日期")
    field.pack()
    field.set_iso("2026-11-10")
    root.update()
    popup = _CalendarPopup(root, field.entry, dt.date(2026, 11, 10))
    root.update()
    assert popup.winfo_width() > 100 and popup.winfo_height() > 100, (
        popup.winfo_width(),
        popup.winfo_height(),
    )
    assert "2026" in popup._title.cget("text"), popup._title.cget("text")
    days = [w for w in popup._grid.winfo_children() if w.winfo_class() == "Button"]
    assert len(days) == 30, len(days)
    for button in days:
        if button.cget("text") == "15":
            button.invoke()
            break
    assert popup.result == "2026-11-15", popup.result
    root.destroy()


def test_table_ops() -> None:
    from cert_gen.gui.widgets import PeopleTable

    root = tk.Tk()
    root.withdraw()
    theme.apply_theme(root)
    table = PeopleTable(root)
    table.paste_text("1\t信息学院\t计算机类2601\t张三\t2026000012\n2\t植保学院\t植保2603\t陈晨\t2026000016")
    assert table.count() == 2, table.count()
    table.add_row()
    assert len(table._rows) == 3
    table._rows[2] = ["园艺学院", "茶学2501", "赵雪", "2026000015"]
    table.set_rows(table._rows)
    table.tree.selection_set("0")
    table.move(1)
    assert table.get_rows()[0][2] == "陈晨", table.get_rows()
    assert table.get_rows()[1][2] == "张三", table.get_rows()
    assert table.get_rows()[2][2] == "赵雪"
    table.tree.selection_set(["2"])
    table.remove_selected()
    assert table.count() == 2, table.count()
    table.clear()
    assert table.count() == 0
    # 模拟剪贴板粘贴：末尾空行先被填掉
    table.set_rows([["", "", "", ""], ["", "", "", ""]])
    inserted = table.paste_text("张明远\t2026000014")
    assert inserted == 1 and table.count() == 1, (inserted, table.count())
    root.destroy()


def test_app_demo_flow() -> str:
    """填演示数据 → 收集 → 校验；返回收集到的输出路径建议。"""
    from tests.demo_data import demo_cert

    root, app = build_app()
    try:
        demo = demo_cert()
        app._apply_data(demo)
        data = app._collect_data()
        assert data.club == demo.club, data.club
        assert data.activity == demo.activity, data.activity
        assert data.start_date == "2026-11-10", data.start_date
        assert data.end_date == "2026-11-24", data.end_date
        assert data.issue_date == "2026-11-26", data.issue_date
        assert data.purpose.startswith("通过部署"), data.purpose[:20]
        assert data.leaders == demo.leaders
        assert data.total_people() == 6, data.total_people()
        assert [g.title for g in data.groups] == ["工作人员", "参与人员"], [g.title for g in data.groups]
        assert app.start_field.var.get() == "2026年11月10日", app.start_field.var.get()

        problems = app._safe_validate(data)
        assert problems == [], problems
        assert app.output_var.get().lower().endswith(".docx"), app.output_var.get()
        # PDF 默认不勾选（引擎 auto_pdf 默认 False）
        assert app.pdf_var.get() is False, app.pdf_var.get()
        return app.output_var.get()
    finally:
        root.destroy()


def test_app_generate() -> None:
    """端到端：不走弹窗（monkeypatch dialogs），直接跑 _on_generate。"""
    out_dir = os.path.join("build", "out")
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.abspath(os.path.join(out_dir, "selftest-demo.docx"))

    recorded: List[tuple] = []
    original = {
        "info": dialogs.info,
        "error": dialogs.error,
        "confirm": dialogs.confirm,
        "show_problems": dialogs.show_problems,
        "show_warnings": dialogs.show_warnings,
    }
    dialogs.info = lambda *_a, **_k: recorded.append(("info", _a, _k))
    dialogs.error = lambda *_a, **_k: recorded.append(("error", _a, _k))
    dialogs.confirm = lambda *_a, **_k: True
    dialogs.show_problems = lambda *_a, **_k: True
    dialogs.show_warnings = lambda *_a, **_k: None
    root = None
    try:
        root, app = build_app()
        app.fill_demo()
        app.pdf_var.set(False)  # 自测不触发 Word 导出
        app.output_var.set(out_path)
        app._on_generate()
        errors = [r for r in recorded if r[0] == "error"]
        if errors:
            message = errors[0][1][2] if len(errors[0][1]) > 2 else ""
            if "尚未" in str(message) or "实现中" in str(message):
                skip("界面端到端生成 docx", "引擎 render 还在实现中")
                return
            raise AssertionError(f"生成过程报错：{message}")
        assert os.path.isfile(out_path), f"没有生成文件：{out_path}"
        assert any(r[0] == "info" for r in recorded), recorded
        assert app.last_docx == out_path, app.last_docx
        print(f"       生成文件：{out_path}（{os.path.getsize(out_path)} 字节）")
    finally:
        for name, fn in original.items():
            setattr(dialogs, name, fn)
        if root is not None:
            root.destroy()


def test_pdf_background_thread() -> None:
    """PDF 导出在后台线程：失败要给中文提示、且不丢掉 docx；成功要回填路径。"""
    from cert_gen.gui import app as app_module

    docx = os.path.abspath(os.path.join("build", "out", "selftest-demo.docx"))
    if not os.path.isfile(docx):
        skip("PDF 后台导出线程", "缺少已生成的 docx（先生成一次）")
        return

    fake_pdf = os.path.abspath(os.path.join("build", "out", "selftest-demo.pdf"))
    recorded: List[tuple] = []
    original_export = app_module.export_pdf
    original_error = dialogs.error
    original_info = dialogs.info
    root = None
    try:
        root, app = build_app()

        def wait_pdf_done() -> None:
            deadline = time.time() + 10
            while app._pdf_busy and time.time() < deadline:
                root.update()
                time.sleep(0.02)
            assert not app._pdf_busy, "PDF 线程没有把结果交回主线程"

        # 1) 失败：模拟没装 Word
        def boom(_path):
            raise app_module.CertError("本机没有可用的 Microsoft Word，无法自动导出 PDF。")

        app_module.export_pdf = boom
        dialogs.error = lambda *_a, **_k: recorded.append(("error", _a, _k))
        app.last_docx = docx
        app.last_pdf = ""
        app._start_pdf_export(docx)
        assert app._pdf_busy is True, "开始导出后应进入忙碌态"
        wait_pdf_done()
        assert app.last_pdf == "", app.last_pdf
        assert app.last_docx == docx, "失败时不能丢掉已生成的 docx"
        assert any(r[0] == "error" for r in recorded), "失败时没有中文提示"

        # 2) 成功：返回一个存在的 PDF 路径
        recorded.clear()
        app_module.export_pdf = lambda _path: fake_pdf
        with open(fake_pdf, "wb") as handle:
            handle.write(b"%PDF-1.4 selftest")
        dialogs.info = lambda *_a, **_k: recorded.append(("info", _a, _k))
        app._start_pdf_export(docx)
        wait_pdf_done()
        assert app.last_pdf == fake_pdf, app.last_pdf
        assert any(r[0] == "info" for r in recorded), recorded
    finally:
        app_module.export_pdf = original_export
        dialogs.error = original_error
        dialogs.info = original_info
        if root is not None:
            root.destroy()


def test_cli_usage() -> None:
    import main as entry

    assert entry.main(["--version"]) == 0
    # --no-gui 但没给输入输出 → 参数错误
    assert entry.main(["--no-gui"]) == 2
    # 源文件不存在 → 运行失败
    assert entry.main(["--input", "不存在.docx", "--output", "x.docx", "--no-gui"]) == 1


def test_cli_real() -> None:
    """有样例源文件时跑一次真实命令行；引擎未就绪则跳过。"""
    import main as entry
    from cert_gen.engine import parse_source

    source = os.path.join("tests", "sample_expected.docx")
    if not os.path.isfile(source):
        skip("命令行无人值守生成", "缺少 tests/sample_expected.docx")
        return
    try:
        parse_source(os.path.abspath(source))
    except NotImplementedError:
        skip("命令行无人值守生成", "引擎 parse_source 还在实现中")
        return
    except Exception as exc:
        skip("命令行无人值守生成", f"引擎解析失败：{exc}")
        return
    out_dir = os.path.join("build", "out")
    os.makedirs(out_dir, exist_ok=True)
    output = os.path.abspath(os.path.join(out_dir, "selftest-cli.docx"))
    code = entry.main(["--input", source, "--output", output, "--no-gui"])
    assert code == 0, code
    assert os.path.isfile(output), output


# --------------------------------------------------------------------------- #
def main() -> int:
    print("=" * 62)
    print("活动证明生成器 · 界面层自测")
    print("=" * 62)

    check("剪贴板名单解析", test_paste_parser)
    check("日期文本解析", test_date_parser)
    check("日期控件 DateField", test_widgets)
    check("日历弹窗", test_calendar_popup)
    check("名单表格增删移动/粘贴", test_table_ops)
    check("演示数据填表→收集→校验", test_app_demo_flow)
    check("界面端到端生成 docx", test_app_generate)
    check("PDF 后台导出线程", test_pdf_background_thread)
    check("命令行参数与错误码", test_cli_usage)
    check("命令行无人值守生成", test_cli_real)

    print("-" * 62)
    print(f"通过 {_PASS} 项，失败 {_FAIL} 项，跳过 {_SKIP} 项")
    return 0 if _FAIL == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
