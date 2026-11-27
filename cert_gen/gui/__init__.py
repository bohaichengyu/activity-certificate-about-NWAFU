# -*- coding: utf-8 -*-
"""图形界面包。

对外只暴露 run_gui()，这样命令行模式不需要导入 tkinter。
"""
from __future__ import annotations

__all__ = ["run_gui"]


def run_gui(demo: bool = False) -> int:
    """启动图形界面；demo=True 时启动后自动填入演示数据（开发调试用）。"""
    from .app import run

    return run(demo=demo)
