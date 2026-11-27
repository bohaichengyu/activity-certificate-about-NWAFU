# -*- coding: utf-8 -*-
"""活动证明生成器 · 引擎包

对外只有 5 个函数，界面层与命令行层都只调用这些。
所有函数都不弹窗、不打印、不阻塞，异常统一抛 CertError。
"""
from __future__ import annotations

from .model import CertData, Group, Person, GROUP_TITLES


class CertError(Exception):
    """可预期的业务错误（文件不存在、格式不对、模板损坏等），消息可直接展示给用户。"""


def default_template_path() -> str:
    """返回内置模板的绝对路径（源码运行 / PyInstaller 打包后都能用）。"""
    from ._paths import default_template_path as _p

    return _p()


def parse_source(path: str) -> CertData:
    """读取 .docx 源文件，自动识别活动信息与名单。识别不到时字段留空并写入 warnings。"""
    from ._extract import parse_source as _parse

    return _parse(path)


def render(data: CertData, out_path: str, template_path: str | None = None) -> str:
    """按模板生成正式文档，返回实际输出路径。"""
    from ._render import render as _render

    return _render(data, out_path, template_path)


def validate(data: CertData) -> list[str]:
    """检查数据是否足以生成一份合格的证明，返回问题列表（空列表=可生成）。"""
    from ._validate import validate as _validate

    return _validate(data)


def export_pdf(docx_path: str, pdf_path: str | None = None) -> str:
    """用本机 Word 导出 PDF，返回 PDF 路径。没有 Word 时抛 CertError。"""
    from ._pdf import export_pdf as _export

    return _export(docx_path, pdf_path)


def load_settings() -> dict:
    from ._settings import load_settings as _ls

    return _ls()


def save_settings(data: dict) -> None:
    from ._settings import save_settings as _ss

    _ss(data)


__all__ = [
    "CertData",
    "Group",
    "Person",
    "GROUP_TITLES",
    "CertError",
    "default_template_path",
    "parse_source",
    "render",
    "validate",
    "export_pdf",
    "load_settings",
    "save_settings",
]
