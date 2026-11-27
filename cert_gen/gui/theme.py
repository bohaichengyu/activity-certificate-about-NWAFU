# -*- coding: utf-8 -*-
"""界面主题：高 DPI 适配、字体选择与 ttk 样式表。

本模块只负责「外观」，不含任何业务逻辑。主窗口、日历弹窗、问题清单对话框
都从这里取配色和字体，保证整体风格一致。
"""
from __future__ import annotations

import ctypes
import sys
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

APP_TITLE = "活动证明生成器"
APP_VERSION = "1.0.0"
APP_SUBTITLE = "社团活动证明 · 套用官方模板一键生成"

# ---------- 配色：浅灰底 + 白色输入区 + 墨蓝主色 ----------
BG = "#F4F6FA"          # 页面底色
CARD = "#FFFFFF"        # 输入框/表格底色
BORDER = "#D5DBE7"      # 边框
TEXT = "#1E2430"        # 正文
MUTED = "#6B7280"       # 次要说明文字
PRIMARY = "#1A5FB4"     # 主色（墨蓝）
PRIMARY_DARK = "#164E93"
HEADER_BG = "#1A5FB4"   # 顶部标题条
HEADER_SUB = "#C6D8F0"  # 标题条副文字
OK = "#1E7B34"
WARN = "#B45309"
ERROR = "#B91C1C"
SELECTED = "#2A6FCB"

# 中文界面优先使用微软雅黑；系统缺失时依次降级
_FONT_CANDIDATES = (
    "Microsoft YaHei UI",
    "Microsoft YaHei",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "PingFang SC",
    "SimHei",
)


def enable_dpi_awareness() -> None:
    """在创建 Tk() 之前调用，声明进程支持高 DPI，避免系统位图拉伸导致的糊字。"""
    if sys.platform != "win32":
        return
    try:
        # 1 = SYSTEM_DPI_AWARE：Tk 8.6 配合 tk scaling 能得到清晰的文字
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
        return
    except Exception:
        pass
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


def _set_app_user_model_id() -> None:
    """让任务栏把程序显示为独立应用（而不是 python.exe），顺带让图标更正常。"""
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CertGen.App.1")
    except Exception:
        pass


def _pick_font_family(root: tk.Misc) -> str:
    """挑一个系统里存在的中文字体，避免出现方块字。"""
    try:
        families = set(tkfont.families(root))
    except Exception:
        return "TkDefaultFont"
    for name in _FONT_CANDIDATES:
        if name in families:
            return name
    return "TkDefaultFont"


def fit_scaling(root: tk.Tk) -> float:
    """按屏幕实际 DPI 设置 Tk 缩放比例，使字体与控件尺寸在高分屏下比例正确。"""
    try:
        dpi = float(root.winfo_fpixels("1i"))
        scale = dpi / 72.0
        # 限制在合理区间，避免某些远程桌面返回异常 DPI 时界面失控
        scale = max(1.0, min(scale, 3.0))
        root.tk.call("tk", "scaling", scale)
        return scale
    except Exception:
        return 1.0


# 复选框图标：22x16 PNG（左侧方框 + 右侧 6px 间距），base64 内联。
# 用自绘图标是为了在 clam 主题下也显示成“方框 + 勾”，而不是默认那个容易被误读成叉的符号。
_CHECK_ICONS = {
    "on": "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAfUlEQVR4nGNgoBFgROZUtMz4T6zGjpoMFL04QUXLjP+kAKIcQaqhxBjOxEACkE7YSrRaJlINlSbScJJcDAJPF3gzUM1gaRKCAK/B0kgGIbOJdS0IsOAyVBrNlaQYitXFT7EYQKqhWA0m1yCiI+8p1HCKLamgcpamfSFEbQAAb5q6/Qc+lNcAAAAASUVORK5CYII=",
    "off": "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAQ0lEQVR4nGNgoBFgROZUtMz4T6zGjpoMFL04QUXLjP+kAKIcQaqhxBjOxEAjwDRqMAyMBsUQDgqaZWlGZA5NCiFqAwD+d6L793zn/gAAAABJRU5ErkJggg==",
    "on_disabled": "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAi0lEQVR4nGNgoBFgROYsXrPrP7EaY0PcGIkyePGaXf9dHSyJdtHuA8fxGs5EjqEgAFKPz4dgg4kF6/ZdJlotE6mGriPScJJcDAJBTroMVDN4HQlBgNfgdUgGIbOJdS0IsOAydB2aK0kxFKuLg7AYQKqhWA0m1yCiIy8Iaji5ltAsSzMic6hZCNEMAAC3+zWn8LkG4QAAAABJRU5ErkJggg==",
    "off_disabled": "iVBORw0KGgoAAAANSUhEUgAAABYAAAAQCAYAAAAS7Y8mAAAAU0lEQVR4nGNgoBFgROYsXrPrP7EaY0PcGIkyePGaXf9dHSyJdtHuA8fxGs5EjqEgAFKPz4dgg2kBRg2Gg9GgGOpBERvixgjKoqQAQlmaZoUQzQAATNgdGurbX7oAAAAASUVORK5CYII=",
}


# 复选框图片必须一直持有引用，否则 PhotoImage 被回收后 Tcl 里的图片会被删除，方框变空白
_CHECK_IMAGES: dict = {}


def _install_check_indicator(root: tk.Tk, style: ttk.Style) -> None:
    """自绘复选框样式 App.TCheckbutton（失败就退回默认样式，不影响功能）。"""
    try:
        for key, data in _CHECK_ICONS.items():
            _CHECK_IMAGES[key] = tk.PhotoImage(master=root, data=data)
        images = _CHECK_IMAGES
    except Exception:
        return
    try:
        style.element_create(
            "App.Check.indicator",
            "image",
            images["off"],
            ("selected", images["on"]),
            ("disabled", images["off_disabled"]),
            ("disabled", "selected", images["on_disabled"]),
            ("active", images["off"]),
            ("active", "selected", images["on"]),
        )
        style.layout(
            "App.TCheckbutton",
            [
                (
                    "Checkbutton.padding",
                    {
                        "sticky": "nswe",
                        "children": [
                            ("App.Check.indicator", {"side": "left", "sticky": ""}),
                            ("Checkbutton.label", {"side": "left", "sticky": "nswe"}),
                        ],
                    },
                )
            ],
        )
    except tk.TclError:
        return
    style.configure("App.TCheckbutton", background=BG, foreground=TEXT, padding=(2, 3))
    style.map(
        "App.TCheckbutton",
        background=[("active", BG), ("disabled", BG)],
        foreground=[("disabled", "#9AA3B2")],
    )


def apply_theme(root: tk.Tk) -> str:
    """应用统一样式，返回实际使用的中文字体名。"""
    family = _pick_font_family(root)

    # 统一命名字体（Tk 会按 tk scaling 自动换算像素大小）
    for name, size in (
        ("TkDefaultFont", 10),
        ("TkTextFont", 10),
        ("TkMenuFont", 10),
        ("TkHeadingFont", 10),
        ("TkCaptionFont", 11),
        ("TkTooltipFont", 9),
    ):
        try:
            tkfont.nametofont(name).configure(family=family, size=size)
        except Exception:
            pass

    style = ttk.Style(root)
    try:
        style.theme_use("clam")  # clam 允许自定义配色，Windows 默认主题会忽略 color
    except tk.TclError:
        pass

    base = tkfont.Font(root=root, family=family, size=10)
    bold = tkfont.Font(root=root, family=family, size=10, weight="bold")
    title_font = tkfont.Font(root=root, family=family, size=15, weight="bold")
    section_font = tkfont.Font(root=root, family=family, size=10, weight="bold")
    hint_font = tkfont.Font(root=root, family=family, size=9)
    row_height = max(int(base.metrics("linespace") * 1.75), 24)

    style.configure(".", font=base, background=BG, foreground=TEXT)
    style.configure("TFrame", background=BG)
    style.configure("Card.TFrame", background=CARD)
    style.configure("TLabel", background=BG, foreground=TEXT)
    style.configure("Card.TLabel", background=CARD, foreground=TEXT)
    style.configure("Muted.TLabel", background=BG, foreground=MUTED, font=hint_font)
    style.configure("Hint.TLabel", background=BG, foreground=MUTED, font=hint_font)
    style.configure("Error.TLabel", background=BG, foreground=ERROR, font=bold)
    style.configure("Title.TLabel", background=HEADER_BG, foreground="#FFFFFF", font=title_font)
    style.configure("Subtitle.TLabel", background=HEADER_BG, foreground=HEADER_SUB, font=hint_font)
    style.configure("Header.TFrame", background=HEADER_BG)
    style.configure("Status.TFrame", background="#ECEFF5")
    style.configure("Status.TLabel", background="#ECEFF5", foreground=MUTED, font=hint_font)
    style.configure("Section.TLabel", background=BG, foreground=PRIMARY, font=section_font)
    # 顶部提示条（识别警告 / 名单为空等）
    style.configure("Notice.TFrame", background="#FFF4E0")
    style.configure("Notice.TLabel", background="#FFF4E0", foreground="#8A4B08", font=bold)

    # ---- 按钮 ----
    style.configure(
        "TButton",
        padding=(14, 6),
        background=CARD,
        foreground=TEXT,
        bordercolor=BORDER,
        focusthickness=1,
        focuscolor=PRIMARY,
        relief="flat",
    )
    style.map(
        "TButton",
        background=[("disabled", "#F0F2F6"), ("pressed", "#E2E8F2"), ("active", "#EAF0FA")],
        foreground=[("disabled", "#9AA3B2")],
        bordercolor=[("active", PRIMARY)],
    )
    style.configure(
        "Accent.TButton",
        padding=(18, 7),
        background=PRIMARY,
        foreground="#FFFFFF",
        bordercolor=PRIMARY,
    )
    style.map(
        "Accent.TButton",
        background=[("disabled", "#A9C0DE"), ("pressed", PRIMARY_DARK), ("active", PRIMARY)],
        foreground=[("disabled", "#F2F5FA")],
    )
    style.configure("Small.TButton", padding=(9, 3))

    # ---- 输入控件 ----
    style.configure(
        "TEntry",
        fieldbackground=CARD,
        background=CARD,
        bordercolor=BORDER,
        lightcolor=BORDER,
        darkcolor=BORDER,
        padding=(5, 4),
    )
    style.map("TEntry", bordercolor=[("focus", PRIMARY)], lightcolor=[("focus", PRIMARY)])
    style.configure(
        "TCombobox",
        fieldbackground=CARD,
        background=CARD,
        bordercolor=BORDER,
        arrowcolor=PRIMARY,
        padding=(5, 3),
    )
    style.map("TCombobox", fieldbackground=[("readonly", CARD)], bordercolor=[("focus", PRIMARY)])
    style.configure("TCheckbutton", background=BG, foreground=TEXT, focuscolor=BG)
    style.map("TCheckbutton", background=[("active", BG)], foreground=[("disabled", "#9AA3B2")])
    style.configure("Card.TCheckbutton", background=CARD, foreground=TEXT)
    style.map("Card.TCheckbutton", background=[("active", CARD)])

    # ---- 分组框 ----
    style.configure("TLabelframe", background=BG, bordercolor=BORDER, borderwidth=1, relief="solid")
    style.configure(
        "TLabelframe.Label",
        background=BG,
        foreground=PRIMARY,
        font=bold,
    )

    # ---- 表格 ----
    style.configure(
        "Treeview",
        background=CARD,
        fieldbackground=CARD,
        foreground=TEXT,
        rowheight=row_height,
        borderwidth=0,
        relief="flat",
    )
    style.configure(
        "Treeview.Heading",
        background="#E7EDF6",
        foreground=TEXT,
        font=bold,
        padding=(6, 5),
        relief="flat",
        bordercolor=BORDER,
    )
    style.map(
        "Treeview.Heading",
        background=[("active", "#DCE6F4")],
    )
    style.map(
        "Treeview",
        background=[("selected", SELECTED)],
        foreground=[("selected", "#FFFFFF")],
    )

    # ---- Notebook 选项卡 ----
    style.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(2, 6, 2, 0))
    style.configure(
        "TNotebook.Tab",
        background="#E3E9F3",
        foreground=MUTED,
        padding=(20, 8),
        font=base,
    )
    style.map(
        "TNotebook.Tab",
        background=[("selected", CARD), ("active", "#EDF1F8")],
        foreground=[("selected", PRIMARY)],
        expand=[("selected", (0, 0, 0, 0))],
    )
    style.configure("TNotebook.Client", background=BG)
    style.configure("TSeparator", background=BORDER)
    style.configure(
        "Vertical.TScrollbar",
        background="#D9DFE9",
        troughcolor="#F0F2F6",
        bordercolor="#F0F2F6",
        arrowcolor=PRIMARY,
    )
    style.configure(
        "Horizontal.TScrollbar",
        background="#D9DFE9",
        troughcolor="#F0F2F6",
        bordercolor="#F0F2F6",
        arrowcolor=PRIMARY,
    )
    style.configure(
        "TProgressbar",
        background=PRIMARY,
        troughcolor="#E4E9F2",
        bordercolor="#E4E9F2",
        lightcolor=PRIMARY,
        darkcolor=PRIMARY,
    )
    style.configure("TPanedwindow", background=BG)
    style.configure("Sash", background=BG, sashthickness=6)

    _install_check_indicator(root, style)
    _set_app_user_model_id()
    return family
