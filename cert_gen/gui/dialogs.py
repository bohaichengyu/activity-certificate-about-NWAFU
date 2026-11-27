# -*- coding: utf-8 -*-
"""统一样式的中文对话框。

系统 messagebox 的按钮文字跟随系统语言，为了在任何机器上都显示简体中文，
这里用 Toplevel 自己画一套：信息 / 错误 / 确认 / 问题清单。
"""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Optional, Sequence

from . import theme


def _center(window: tk.Toplevel, parent: Optional[tk.Misc], width: int, height: int) -> None:
    window.update_idletasks()
    try:
        if parent is not None:
            px, py = parent.winfo_rootx(), parent.winfo_rooty()
            pw, ph = parent.winfo_width(), parent.winfo_height()
        else:
            px = py = 0
            pw = ph = 0
    except Exception:
        px = py = pw = ph = 0
    sw, sh = window.winfo_screenwidth(), window.winfo_screenheight()
    x = px + (pw - width) // 2
    y = py + (ph - height) // 3
    x = max(10, min(x, sw - width - 10))
    y = max(10, min(y, sh - height - 40))
    window.geometry(f"{width}x{height}+{x}+{y}")


class _Dialog(tk.Toplevel):
    """所有对话框的基类：白底卡片 + 底部按钮条。"""

    def __init__(self, parent: Optional[tk.Misc], title: str, width: int = 520, height: int = 260):
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.configure(bg=theme.CARD)
        self.resizable(False, False)
        self._parent = parent
        self._width, self._height = width, height
        self.body = tk.Frame(self, bg=theme.CARD, padx=20, pady=16)
        self.body.pack(fill="both", expand=True)
        self.buttons = tk.Frame(self, bg=theme.CARD, padx=20, pady=(0, 14))
        self.buttons.pack(fill="x")
        self.bind("<Escape>", lambda _e: self._close(False))

    def _add_button(self, text: str, value, accent: bool = False, side: str = "right") -> ttk.Button:
        button = ttk.Button(
            self.buttons,
            text=text,
            style="Accent.TButton" if accent else "TButton",
            command=lambda: self._close(value),
        )
        button.pack(side=side, padx=(8, 0))
        return button

    def _close(self, value) -> None:
        self.result = value
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    def _show(self) -> None:
        _center(self, self._parent, self._width, self._height)
        self.deiconify()
        try:
            if self._parent is not None:
                self.transient(self._parent.winfo_toplevel())
        except Exception:
            pass
        try:
            self.grab_set()
        except Exception:
            pass
        self.focus_force()
        self.wait_window()

    # -- 常用内容构件 -- #
    def add_title(self, text: str) -> tk.Label:
        label = tk.Label(
            self.body,
            text=text,
            bg=theme.CARD,
            fg=theme.TEXT,
            font=(_family(), 12, "bold"),
            anchor="w",
            justify="left",
        )
        label.pack(fill="x", pady=(0, 8))
        return label

    def add_message(self, text: str) -> tk.Label:
        label = tk.Label(
            self.body,
            text=text,
            bg=theme.CARD,
            fg=theme.TEXT,
            font=(_family(), 10),
            anchor="w",
            justify="left",
            wraplength=self._width - 60,
        )
        label.pack(fill="x")
        return label

    def add_list(self, lines: Sequence[str], height: int = 8) -> tk.Text:
        frame = tk.Frame(self.body, bg=theme.CARD, highlightthickness=1,
                         highlightbackground=theme.BORDER)
        frame.pack(fill="both", expand=True, pady=(10, 0))
        text = tk.Text(
            frame,
            height=height,
            bg="#FBFCFE",
            fg=theme.TEXT,
            relief="flat",
            bd=0,
            wrap="word",
            font=(_family(), 10),
            padx=8,
            pady=6,
            cursor="arrow",
        )
        scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        for line in lines:
            text.insert("end", line.rstrip() + "\n")
        text.configure(state="disabled")
        return text


def _family() -> str:
    try:
        from tkinter import font as tkfont

        return tkfont.nametofont("TkDefaultFont").cget("family")
    except Exception:
        return "Microsoft YaHei UI"


# --------------------------------------------------------------------------- #
# 对外接口
# --------------------------------------------------------------------------- #
def info(parent: Optional[tk.Misc], title: str, message: str) -> None:
    dialog = _Dialog(parent, title, width=520, height=230)
    dialog.add_title(title)
    dialog.add_message(message)
    dialog._add_button("知道了", True, accent=True)
    dialog.result = None
    dialog._show()


def error(parent: Optional[tk.Misc], title: str, message: str) -> None:
    dialog = _Dialog(parent, "出错了 · " + title, width=560, height=280)
    dialog.add_title("⚠ " + title)
    dialog.add_message(message)
    dialog._add_button("知道了", True, accent=True)
    dialog.result = None
    dialog._show()


def confirm(
    parent: Optional[tk.Misc],
    title: str,
    message: str,
    *,
    ok_text: str = "确定",
    cancel_text: str = "取消",
) -> bool:
    dialog = _Dialog(parent, title, width=520, height=240)
    dialog.add_title(title)
    dialog.add_message(message)
    dialog._add_button(ok_text, True, accent=True)
    dialog._add_button(cancel_text, False)
    dialog.result = False
    dialog._show()
    return bool(dialog.result)


def show_problems(
    parent: Optional[tk.Misc],
    problems: Sequence[str],
    *,
    title: str = "生成前检查发现以下问题",
    ok_text: str = "仍然生成",
    cancel_text: str = "返回修改",
    single: bool = False,
) -> bool:
    """列出中文问题清单；返回 True 表示“我知道有问题，仍然生成”。"""
    height = min(560, 300 + 22 * min(len(problems), 12))
    dialog = _Dialog(parent, title, width=620, height=height)
    dialog.add_title(f"{'检查结果' if single else '发现'} {len(problems)} 个需要注意的问题")
    dialog.add_message(
        "以下内容可能让生成的证明不完整。" if single else "以下内容可能让生成的证明不完整，建议先返回修改；也可以忽略并继续生成。"
    )
    dialog.add_list([f"{i}. {p}" for i, p in enumerate(problems, 1)], height=min(14, max(4, len(problems))))
    dialog._add_button(ok_text, True, accent=True)
    if not single:
        dialog._add_button(cancel_text, False)
    dialog.result = False
    dialog._show()
    return bool(dialog.result)


def show_warnings(parent: Optional[tk.Misc], warnings: Sequence[str]) -> None:
    """展示解析/生成过程中的提醒（不拦截流程）。"""
    if not warnings:
        return
    height = min(520, 260 + 20 * min(len(warnings), 12))
    dialog = _Dialog(parent, "识别结果提示", width=600, height=height)
    dialog.add_title("源文件已识别，但有几处需要你确认")
    dialog.add_message("下面这些内容没能自动识别或可能不准确，请检查表单后手动补全：")
    dialog.add_list([f"• {w}" for w in warnings], height=min(12, max(3, len(warnings))))
    dialog._add_button("知道了", True, accent=True)
    dialog.result = None
    dialog._show()
