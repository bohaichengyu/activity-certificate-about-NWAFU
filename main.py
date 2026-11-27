# -*- coding: utf-8 -*-
"""活动证明生成器 · 程序入口。

两种运行方式：

1. 图形界面（双击 exe 或直接 `python main.py`）——给不懂电脑的同学用；
2. 命令行（无人值守 / 批量）：
   ``python main.py --input 源.docx --output 输出.docx [--template 模板.docx] [--pdf] [--no-gui]``

退出码：0 成功；1 运行失败；2 参数错误；3 校验未通过（仅在 --strict 下）。
"""
from __future__ import annotations

import argparse
import os
import sys

# 保证从任意目录运行时都能 import cert_gen
_ROOT = os.path.dirname(os.path.abspath(__file__))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

APP_TITLE = "活动证明生成器"
APP_VERSION = "1.0.0"


def _fix_console_encoding() -> None:
    """Windows 控制台默认 GBK，打印中文可能抛 UnicodeEncodeError，这里统一兜底。"""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is None:
            continue
        try:
            stream.reconfigure(errors="replace")  # type: ignore[attr-defined]
        except Exception:
            pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="certgen",
        description=f"{APP_TITLE}：把社团活动信息套用官方模板，生成正式的活动证明 Word 文档。",
        epilog=(
            "示例：\n"
            "  python main.py                     打开图形界面\n"
            "  python main.py --demo              打开界面并填入演示数据（开发调试）\n"
            "  python main.py --input 活动.docx --output 活动证明.docx --pdf --no-gui\n"
            "\n"
            "退出码：0 成功；1 运行失败；2 参数错误；3 校验未通过（仅 --strict）。"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("--input", "-i", metavar="源文件", help="活动信息源 .docx 文件")
    parser.add_argument("--output", "-o", metavar="输出文件", help="生成的 .docx 保存路径")
    parser.add_argument("--template", "-t", metavar="模板", help="自定义模板 .docx，默认用内置模板")
    parser.add_argument("--pdf", action="store_true", help="生成后用本机 Word 导出 PDF")
    parser.add_argument("--no-gui", action="store_true", help="不打开界面，直接命令行生成")
    parser.add_argument("--strict", action="store_true", help="校验不通过时以退出码 3 结束（不生成）")
    parser.add_argument("--demo", action="store_true", help="打开界面并填入演示数据（开发调试）")
    parser.add_argument("--version", "-v", action="store_true", help="显示版本号后退出")
    return parser


# --------------------------------------------------------------------------- #
# 命令行模式
# --------------------------------------------------------------------------- #
def run_cli(args: argparse.Namespace) -> int:
    """无人值守地跑完「解析 → 校验 → 生成 → 可选 PDF」，返回退出码。"""
    from cert_gen.engine import (
        CertError,
        export_pdf,
        parse_source,
        render,
        validate,
    )

    if not args.input or not args.output:
        print("参数错误：命令行模式必须同时提供 --input 与 --output。", file=sys.stderr)
        print(
            "示例：python main.py --input 活动.docx --output 输出\\活动证明.docx --no-gui",
            file=sys.stderr,
        )
        return 2

    source = os.path.abspath(args.input)
    if not os.path.isfile(source):
        print(f"错误：找不到源文件：{source}", file=sys.stderr)
        return 1

    template = os.path.abspath(args.template) if args.template else None
    if template and not os.path.isfile(template):
        print(f"错误：找不到模板文件：{template}", file=sys.stderr)
        return 1

    print(f"[1/3] 读取源文件：{source}")
    try:
        data = parse_source(source)
    except CertError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except NotImplementedError as exc:
        print(f"错误：源文件识别功能尚未就绪（{exc}）。", file=sys.stderr)
        return 1
    except Exception as exc:  # 兜底，避免把 traceback 甩给用户
        print(f"错误：识别源文件时出现意外问题：{exc}", file=sys.stderr)
        return 1

    for warning in data.warnings or []:
        print(f"提示：{warning}")

    print(f"[2/3] 检查数据（名单 {data.total_people()} 人）")
    try:
        problems = list(validate(data) or [])
    except Exception as exc:
        print(f"错误：检查数据时出现意外问题：{exc}", file=sys.stderr)
        return 1
    if problems:
        print(f"检查发现 {len(problems)} 个问题：")
        for index, problem in enumerate(problems, 1):
            print(f"  {index}. {problem}")
        if args.strict:
            print("错误：--strict 模式下校验未通过，已停止生成。", file=sys.stderr)
            return 3
        print("提示：未启用 --strict，继续生成。")

    output = args.output.strip().strip('"')
    if not output.lower().endswith(".docx"):
        output += ".docx"
    output = os.path.abspath(output)
    folder = os.path.dirname(output)
    if folder:
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError as exc:
            print(f"错误：无法创建输出目录 {folder}（{exc}）", file=sys.stderr)
            return 1

    print(f"[3/3] 生成文档：{output}")
    try:
        actual = render(data, output, template)
    except CertError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except NotImplementedError as exc:
        print(f"错误：文档生成功能尚未就绪（{exc}）。", file=sys.stderr)
        return 1
    except PermissionError:
        print("错误：输出文件可能正被 Word/WPS 占用，请关闭后重试。", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"错误：生成文档时出现意外问题：{exc}", file=sys.stderr)
        return 1

    actual = actual or output
    print(f"已生成 Word 文档：{actual}")

    if args.pdf:
        print("正在用本机 Word 导出 PDF…")
        try:
            pdf_path = export_pdf(actual)
            print(f"已导出 PDF：{pdf_path}")
        except CertError as exc:
            print(f"错误：{exc}", file=sys.stderr)
            print("提示：Word 文档已经生成，可以手动另存为 PDF。", file=sys.stderr)
            return 1
        except Exception as exc:
            print(f"错误：导出 PDF 时出现意外问题：{exc}", file=sys.stderr)
            return 1

    print("完成。")
    return 0


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main(argv: list[str] | None = None) -> int:
    _fix_console_encoding()
    raw_argv = list(sys.argv[1:] if argv is None else argv)
    parser = build_parser()
    args = parser.parse_args(raw_argv)

    if args.version:
        print(f"{APP_TITLE} v{APP_VERSION}")
        return 0

    # 指定了输入/输出、或者显式 --no-gui：走命令行；否则打开界面
    wants_cli = args.no_gui or (not args.demo and bool(args.input or args.output))

    if wants_cli:
        return run_cli(args)

    try:
        from cert_gen.gui import run_gui
    except Exception as exc:  # 极端情况：tkinter 缺失
        print(f"错误：无法加载图形界面（{exc}）。", file=sys.stderr)
        print("可以改用命令行模式：python main.py --input 源.docx --output 输出.docx --no-gui", file=sys.stderr)
        return 1
    return run_gui(demo=args.demo)


if __name__ == "__main__":
    sys.exit(main())
