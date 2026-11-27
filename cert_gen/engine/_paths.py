# -*- coding: utf-8 -*-
"""路径工具：兼容源码运行与 PyInstaller 单文件打包。"""
from __future__ import annotations

import os
import sys


def app_dir() -> str:
    """程序所在目录。PyInstaller 打包后是 exe 所在目录；源码运行时是项目根目录。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    # cert_gen/engine/paths.py -> 上三级
    return os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def resource_dir() -> str:
    """只读资源目录（打包后在 _MEIPASS 临时目录里）。"""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return meipass
    return app_dir()


def default_template_path() -> str:
    """内置模板路径：先找资源目录 assets/template.docx，再找 exe 同级的 template.docx。"""
    candidates = [
        os.path.join(resource_dir(), "assets", "template.docx"),
        os.path.join(app_dir(), "assets", "template.docx"),
        os.path.join(app_dir(), "template.docx"),
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    raise FileNotFoundError(
        "找不到模板 assets/template.docx。\n"
        "源码运行时请把你的官方模板放到项目的 assets 目录；\n"
        "使用打包版时请重新获取一份完整程序（详见 assets/README.md）。"
    )


_config_cache: str | None = None


def config_path() -> str:
    r"""配置文件位置：优先用户配置目录；目录不可写时依次回退，保证设置能落盘。

    1) %APPDATA%\活动证明生成器\config.json   —— 正常情况，不污染桌面和 exe 目录
    2) exe 同目录 config.json                     —— APPDATA 被策略锁死时的便携回退
    3) ~/.cert-gen/config.json                    —— 最后兜底
    """
    global _config_cache
    if _config_cache:
        return _config_cache

    appdata = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Roaming")
    candidates = [
        os.path.join(appdata, "活动证明生成器", "config.json"),
        os.path.join(app_dir(), "config.json"),
        os.path.join(os.path.expanduser("~"), ".cert-gen", "config.json"),
    ]
    for path in candidates:
        folder = os.path.dirname(path)
        try:
            os.makedirs(folder, exist_ok=True)
            probe = os.path.join(folder, ".certgen_write_test")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("1")
            os.remove(probe)
            _config_cache = path
            return path
        except OSError:
            continue
    _config_cache = candidates[-1]
    return _config_cache


def output_dir_default() -> str:
    """默认输出目录：桌面（不存在则用户主目录）。"""
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    return desktop if os.path.isdir(desktop) else os.path.expanduser("~")
