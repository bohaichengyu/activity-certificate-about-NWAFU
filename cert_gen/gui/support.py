# -*- coding: utf-8 -*-
"""界面层的小工具：异常转中文、日志、打开文件、文件名清洗。"""
from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import traceback
from typing import Optional

_INVALID_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')
_DATE_ONLY = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def log_exception(exc: BaseException, context: str = "") -> str:
    """把未预期异常写入临时日志，返回日志路径；本身绝不抛异常。"""
    path = os.path.join(tempfile.gettempdir(), "certgen-error.log")
    try:
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"\n===== {context or '未命名操作'} =====\n")
            traceback.print_exception(type(exc), exc, exc.__traceback__, file=f)
    except Exception:
        pass
    return path


def describe_exception(exc: BaseException, action: str = "操作") -> str:
    """把异常翻译成面向用户的中文说明（不暴露 traceback）。"""
    name = type(exc).__name__
    text = str(exc).strip()
    if isinstance(exc, PermissionError):
        return (
            f"{action}失败：文件可能正被 Word/WPS 打开或被安全软件锁定。\n"
            "请关闭已打开的同名文档后重试，或换一个输出位置。"
        )
    if isinstance(exc, FileNotFoundError):
        return f"{action}失败：找不到相关文件。\n{text}"
    if isinstance(exc, NotImplementedError):
        return (
            f"{action}失败：这个功能（引擎部分）还在实现中，请稍后重试。\n"
            f"（{text or 'NotImplementedError'}）"
        )
    if isinstance(exc, MemoryError):
        return f"{action}失败：内存不足，请关掉其他程序后重试。"
    detail = text if text else "没有更多信息"
    return f"{action}失败：{detail}\n（错误类型：{name}）"


# --------------------------------------------------------------------------- #
# 路径定位（兼容源码运行与 PyInstaller 打包）
# --------------------------------------------------------------------------- #
def program_dir() -> str:
    """程序目录：打包后是 exe 所在目录；源码运行时是项目根目录。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    # cert_gen/gui/support.py -> gui -> cert_gen -> 项目根目录
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def resource_dir() -> str:
    """只读资源目录：打包后指向 _MEIPASS，源码运行时指向项目根目录。"""
    return getattr(sys, "_MEIPASS", None) or program_dir()


def _first_existing(*candidates: str) -> str:
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return ""


def app_icon_path() -> str:
    """程序图标（可选，缺省就不设置）。"""
    return _first_existing(
        os.path.join(resource_dir(), "assets", "icon.ico"),
        os.path.join(program_dir(), "assets", "icon.ico"),
    )


def manual_path() -> str:
    """给最终用户看的使用说明。"""
    return _first_existing(
        os.path.join(resource_dir(), "docs", "使用说明.md"),
        os.path.join(program_dir(), "docs", "使用说明.md"),
        os.path.join(program_dir(), "使用说明.md"),
    )


# --------------------------------------------------------------------------- #
# 文件与目录操作
# --------------------------------------------------------------------------- #
def safe_filename(name: str, *, fallback: str = "活动证明", max_len: int = 80) -> str:
    """清洗成 Windows 可用的文件名（不含扩展名）。"""
    cleaned = _INVALID_CHARS.sub("", name or "").strip(" .、")
    cleaned = re.sub(r"\s+", " ", cleaned)
    if not cleaned:
        cleaned = fallback
    return cleaned[:max_len]


def suffix_docx(path: str) -> str:
    """确保输出路径以 .docx 结尾。"""
    path = (path or "").strip().strip('"')
    if not path:
        return path
    if path.lower().endswith(".docx"):
        return path
    return path + ".docx"


def open_file(path: str) -> None:
    """用系统默认程序打开文件。"""
    target = os.path.abspath(path)
    if not os.path.isfile(target):
        raise FileNotFoundError(f"文件不存在：{target}")
    if sys.platform == "win32":
        os.startfile(target)  # type: ignore[attr-defined]
    else:  # 仅用于开发环境
        subprocess.run(["xdg-open", target], check=False)


def open_folder_for(path: str) -> None:
    """打开文件所在文件夹并尽量选中该文件。"""
    target = os.path.abspath(path)
    folder = target if os.path.isdir(target) else os.path.dirname(target)
    if not folder:
        raise FileNotFoundError("找不到要打开的文件夹。")
    if sys.platform == "win32":
        if os.path.isfile(target):
            subprocess.run(
                ["explorer", "/select,", os.path.normpath(target)],
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        else:
            os.startfile(folder)  # type: ignore[attr-defined]
    else:
        subprocess.run(["xdg-open", folder], check=False)


def desktop_dir() -> str:
    """桌面目录；不存在时退回用户主目录。"""
    home = os.path.expanduser("~")
    for name in ("Desktop", "桌面"):
        path = os.path.join(home, name)
        if os.path.isdir(path):
            return path
    return home


def normalize_dir(path: Optional[str], fallback: str) -> str:
    """校验目录是否存在，不可用则用兜底目录。"""
    if path and os.path.isdir(path):
        return path
    return fallback
