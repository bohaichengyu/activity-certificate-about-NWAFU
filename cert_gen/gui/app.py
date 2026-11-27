# -*- coding: utf-8 -*-
"""主窗口：活动证明生成器。

界面职责：
1. 选源文件 → 调 parse_source 自动回填；也可以完全不选文件手动填写；
2. 基本信息表单 + 三个分组的名单表格；
3. 生成前调 validate、生成时调 render、可选 export_pdf；
4. 设置项（排序 / 学院顺序 / 自动 PDF / 上次目录）持久化。

所有异常都必须在界面层转成中文提示，不允许把 traceback 抛给用户。
"""
from __future__ import annotations

import os
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, font as tkfont, ttk
from typing import Dict, List, Optional

from ..engine import (
    GROUP_TITLES,
    CertData,
    CertError,
    Group,
    Person,
    default_template_path,
    export_pdf,
    load_settings,
    parse_source,
    render,
    save_settings,
    validate,
)
from . import dialogs, support, theme
from .widgets import DateField, PeopleTable, ScrollFrame, Tooltip

NL = chr(10)  # 统一换行，避免散落的转义

# 模板输入框里对内置模板的显示名（真实路径放在悬停提示里，便于用户理解）
BUILTIN_TEMPLATE_LABEL = "内置模板（官方版）"

TAB_MAKE = "制作证明"
TAB_SETTINGS = "设置"
TAB_HELP = "使用帮助"


_HELP_TEXT = """【三步生成一份活动证明】

第 1 步：选择文件
  · 源文件：包含活动信息和名单的 .docx 文件（选好后自动识别回填）；
  · 输出文件：生成的正式证明保存到哪里，默认在桌面；
  · 套用模板：默认使用程序自带模板，一般不需要改。

第 2 步：核对基本信息
  · 带 * 的是必填项；
  · 日期可以点右侧「▾」用日历选择，也可以直接输入
    2026-11-10 或 2026年11月10日 两种写法；
  · 「活动目的」写成一句话，不要加句号；
  · 「正文点名代表」最多 3 人，用「、」分隔，可留空；
  · 「工作内容」留空时使用模板里的默认写法。

第 3 步：核对人员名单
  · 三个分组：组织人员 / 工作人员 / 参与人员，留空的分组不会写入文档；
  · 双击单元格修改，回车确认并跳到下一行；
  · 选中一行后可「增行 / 删行 / 上移 / 下移」；
  · 可以直接从 Excel 或 WPS 里复制名单，然后在表格里按 Ctrl+V 粘贴。

生成
  · 点「生成文档」会先自动检查一遍，有问题会列出清单，可以选择忽略并继续；
  · 勾选「同时导出 PDF」需要本机安装 Microsoft Word；Word 转 PDF 失败
    不影响 Word 文档本身，可以手动另存为 PDF。

常见问题
  · 提示「找不到匹配的模板」：点模板行的「恢复内置」；
  · 生成的文档被 Word 占用无法写入：先关掉已打开的文档再生成；
  · 学号重复 / 缺姓名：按检查清单里的提示补全即可。

快捷键
  · Ctrl+O    选择源文件
  · F5        检查数据
  · Ctrl+Enter 生成文档
"""


class CertGenApp:
    """整个界面只有一个主窗口类；各页面的构建与业务动作都集中在这里。"""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.settings: dict = load_settings()
        self.last_docx: str = ""
        self.last_pdf: str = ""
        self._warnings: List[str] = []
        self._busy = False
        self._pdf_busy = False
        self._pdf_thread: Optional[threading.Thread] = None
        self._pdf_docx = ""
        self._pdf_queue: "queue.Queue" = queue.Queue()
        self._pdf_deadline = 0.0
        self._notice_detail: List[str] = []
        self._notice_kind = ""
        self._output_manual = False  # 用户是否手工指定过输出文件名
        self._builtin_template = self._resolve_builtin_template()
        self._output_dir = support.normalize_dir(
            str(self.settings.get("last_output_dir") or ""), support.desktop_dir()
        )

        self._init_vars()
        self._build_window()
        self._apply_settings_to_ui()
        self._init_default_state()
        self._bind_shortcuts()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.activity_var.trace_add("write", self._on_activity_changed)
        self.root.after(120, self._focus_start)

    # ------------------------------------------------------------------ #
    # 构建界面
    # ------------------------------------------------------------------ #
    def _init_vars(self) -> None:
        self.source_var = tk.StringVar()
        self.output_var = tk.StringVar()
        self.template_var = tk.StringVar()
        self.template_display_var = tk.StringVar()
        self._template_is_builtin = True
        self.club_var = tk.StringVar()
        self.activity_var = tk.StringVar()
        self.leaders_var = tk.StringVar()
        self.work_var = tk.StringVar()
        self.status_var = tk.StringVar(value="就绪：可以直接填写信息，也可以先选源文件自动识别。")
        self.pdf_var = tk.BooleanVar(value=False)
        self.sort_var = tk.BooleanVar(value=False)
        self.auto_pdf_var = tk.BooleanVar(value=False)

    def _build_window(self) -> None:
        root = self.root
        root.configure(bg=theme.BG)
        root.title(f"{theme.APP_TITLE}  v{theme.APP_VERSION}")
        root.minsize(1040, 700)
        self._center_window(1240, 860)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)
        self._set_window_icon()
        self._build_menubar()
        self._build_header()
        self._build_notebook()
        self._build_action_bar()
        self._build_status_bar()

    def _center_window(self, width: int, height: int) -> None:
        root = self.root
        screen_w = root.winfo_screenwidth()
        screen_h = root.winfo_screenheight()
        width = min(width, max(900, screen_w - 80))
        height = min(height, max(640, screen_h - 120))
        x = max(0, (screen_w - width) // 2)
        y = max(0, (screen_h - height) // 3)
        root.geometry(f"{width}x{height}+{x}+{y}")

    def _set_window_icon(self) -> None:
        icon = support.app_icon_path()
        if not icon:
            return
        try:
            self.root.iconbitmap(default=icon)
        except Exception:
            pass

    def _resolve_builtin_template(self) -> str:
        try:
            return default_template_path()
        except Exception:
            return ""

    def _build_menubar(self) -> None:
        menubar = tk.Menu(self.root, tearoff=0)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="打开源文件…", accelerator="Ctrl+O", command=self._on_pick_source)
        file_menu.add_command(label="选择输出位置…", command=self._on_pick_output)
        file_menu.add_separator()
        file_menu.add_command(label="清空表单", command=self._on_clear_form)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self._on_close)
        menubar.add_cascade(label="文件", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="使用说明", command=lambda: self.notebook.select(self.page_help))
        help_menu.add_command(label="关于", command=self._show_about)
        menubar.add_cascade(label="帮助", menu=help_menu)
        self.root.configure(menu=menubar)

    def _build_header(self) -> None:
        header = ttk.Frame(self.root, style="Header.TFrame", padding=(18, 12, 18, 12))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text=theme.APP_TITLE, style="Title.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(header, text=theme.APP_SUBTITLE, style="Subtitle.TLabel").grid(
            row=1, column=0, sticky="w", pady=(2, 0)
        )
        ttk.Label(header, text=f"v{theme.APP_VERSION}", style="Subtitle.TLabel").grid(
            row=0, column=1, rowspan=2, sticky="e"
        )

    def _build_notebook(self) -> None:
        self.notebook = ttk.Notebook(self.root)
        self.notebook.grid(row=1, column=0, sticky="nsew", padx=10, pady=(8, 2))
        self.page_make = ttk.Frame(self.notebook, padding=(8, 10))
        self.page_settings = ttk.Frame(self.notebook, padding=(16, 14))
        self.page_help = ttk.Frame(self.notebook, padding=(16, 14))
        self.notebook.add(self.page_make, text=TAB_MAKE)
        self.notebook.add(self.page_settings, text=TAB_SETTINGS)
        self.notebook.add(self.page_help, text=TAB_HELP)
        self._build_make_page()
        self._build_settings_page()
        self._build_help_page()

    # ---------- 制作页 ---------- #
    def _build_make_page(self) -> None:
        page = self.page_make
        page.columnconfigure(0, weight=1)
        page.rowconfigure(2, weight=1)
        self._build_notice_bar(page)  # 第 0 行：识别警告提示条（默认隐藏）
        self._build_file_section(page)  # 第 1 行：选择文件

        # 左右两栏用 grid 固定左栏宽度：不依赖 PanedWindow 的 sash 二次定位，
        # 窗口一出现就是最终布局（避免残留像素、内容被裁掉的问题）。
        workspace = ttk.Frame(page)
        workspace.grid(row=2, column=0, sticky="nsew", pady=(8, 0))
        workspace.columnconfigure(0, weight=0, minsize=500)
        workspace.columnconfigure(1, weight=1)
        workspace.rowconfigure(0, weight=1)
        self.workspace = workspace

        left = ttk.Labelframe(workspace, text=" 第 2 步 · 基本信息 ", padding=(12, 6))
        right = ttk.Labelframe(workspace, text=" 第 3 步 · 人员名单 ", padding=(8, 6))
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        right.grid(row=0, column=1, sticky="nsew")
        self._build_form(left)
        self._build_roster(right)

    def _build_notice_bar(self, page: ttk.Frame) -> None:
        """页面顶部的黄色提示条：识别有警告、名单为空时明确告诉用户该做什么。"""
        bar = ttk.Frame(page, style="Notice.TFrame", padding=(12, 7))
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        bar.columnconfigure(0, weight=1)
        self.notice_label = ttk.Label(bar, text="", style="Notice.TLabel", anchor="w")
        self.notice_label.grid(row=0, column=0, sticky="w")
        self.notice_button = ttk.Button(
            bar, text="查看详情", style="Small.TButton", command=self._on_notice_detail
        )
        self.notice_button.grid(row=0, column=1, sticky="e", padx=(10, 0))
        self.notice_bar = bar
        bar.grid_remove()

    def _show_notice(self, text: str, detail: Optional[List[str]] = None, kind: str = "") -> None:
        self._notice_detail = list(detail or [])
        self._notice_kind = kind
        self.notice_label.configure(text=text)
        self.notice_bar.grid()
        if self._notice_detail:
            self.notice_button.grid()
        else:
            self.notice_button.grid_remove()

    def _clear_notice(self) -> None:
        self._notice_detail = []
        self._notice_kind = ""
        try:
            self.notice_bar.grid_remove()
        except Exception:
            pass

    def _on_notice_detail(self) -> None:
        if self._notice_detail:
            dialogs.show_warnings(self.root, self._notice_detail)

    def _update_notice_after_load(self) -> None:
        """源文件识别后，把警告和“名单为空”这两类情况醒目地提示出来。"""
        hints: List[str] = []
        if self._warnings:
            hints.append(f"源文件已读取，但有 {len(self._warnings)} 处内容需要你确认")
        if sum(table.count() for table in self.tables.values()) == 0:
            hints.append("没有识别到人员名单，请在右侧「人员名单」里手动添加")
        if hints:
            self._show_notice("⚠ " + "；".join(hints) + "。", self._warnings, kind="load")
        else:
            self._clear_notice()

    def _focus_start(self) -> None:
        """启动后把焦点放到源文件输入框（用户一般从这里开始）。"""
        try:
            self.source_entry.focus_set()
        except Exception:
            pass

    def _build_file_section(self, page: ttk.Frame) -> None:
        frame = ttk.Labelframe(page, text=" 第 1 步 · 选择文件 ", padding=(12, 6))
        frame.grid(row=1, column=0, sticky="ew")
        frame.columnconfigure(1, weight=1)

        ttk.Label(frame, text="源文件").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=2)
        self.source_entry = ttk.Entry(frame, textvariable=self.source_var)
        self.source_entry.grid(row=0, column=1, sticky="ew", pady=2)
        ttk.Button(frame, text="浏览…", command=self._on_pick_source).grid(
            row=0, column=2, sticky="w", padx=(6, 0), pady=2
        )
        ttk.Button(frame, text="重新识别", command=self._on_reload_source).grid(
            row=0, column=3, sticky="w", padx=(6, 0), pady=2
        )

        ttk.Label(frame, text="输出文件").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=2)
        ttk.Entry(frame, textvariable=self.output_var).grid(row=1, column=1, sticky="ew", pady=2)
        ttk.Button(frame, text="另存为…", command=self._on_pick_output).grid(
            row=1, column=2, sticky="w", padx=(6, 0), pady=2
        )

        ttk.Label(frame, text="套用模板").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=2)
        self.template_entry = ttk.Entry(frame, textvariable=self.template_display_var)
        self.template_entry.grid(row=2, column=1, sticky="ew", pady=2)
        self.template_entry.bind("<Return>", self._on_template_entry_commit)
        self.template_entry.bind("<FocusOut>", self._on_template_entry_commit)
        Tooltip(
            self.template_entry,
            "默认使用程序自带的官方模板；点「选择…」可以换成其他模板文件。",
        )
        ttk.Button(frame, text="选择…", command=self._on_pick_template).grid(
            row=2, column=2, sticky="w", padx=(6, 0), pady=2
        )
        ttk.Button(frame, text="恢复内置", command=self._on_reset_template).grid(
            row=2, column=3, sticky="w", padx=(6, 0), pady=2
        )

    def _build_form(self, container: ttk.Labelframe) -> None:
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)
        scroll = ScrollFrame(container)
        scroll.grid(row=0, column=0, sticky="nsew")
        self.form_scroll = scroll
        body = scroll.body
        body.columnconfigure(1, weight=1)

        row = 0
        row = self._add_field(
            body,
            row,
            "社团全称 *",
            ttk.Entry(body, textvariable=self.club_var),
            tooltip="学校社团的完整名称，例如「计算机技术服务协会」。",
        )
        row = self._add_field(
            body,
            row,
            "活动名称 *",
            ttk.Entry(body, textvariable=self.activity_var),
            tooltip="活动的完整名称，会写进证明正文。",
        )
        self.start_field = DateField(body, label="开始日期", width=12)
        row = self._add_field(
            body,
            row,
            "开始日期 *",
            self.start_field,
            tooltip="点右侧「▾」用日历选择，也可以输入 2026-11-10 或 2026年11月10日。",
        )
        self.end_field = DateField(body, label="结束日期", width=12)
        row = self._add_field(
            body,
            row,
            "结束日期 *",
            self.end_field,
            tooltip="点右侧「▾」用日历选择，也可以输入 2026-11-24 或 2026年11月24日。",
        )

        self.purpose_text = tk.Text(
            body,
            height=3,
            width=20,
            wrap="word",
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=theme.BORDER,
            highlightcolor=theme.PRIMARY,
            bg=theme.CARD,
            fg=theme.TEXT,
            insertbackground=theme.TEXT,
            font=self._text_font(),
            padx=6,
            pady=4,
        )
        row = self._add_field(
            body,
            row,
            "活动目的 *",
            self.purpose_text,
            hint="一句话说明目的，不要加句号",
            tooltip="一句话说明活动目的，不要加句号；会填进正文「旨在…」。",
        )

        row = self._add_field(
            body,
            row,
            "正文点名代表",
            ttk.Entry(body, textvariable=self.leaders_var),
            tooltip="正文里点名的代表，最多 3 人，用「、」分隔；可留空。",
        )
        row = self._add_field(
            body,
            row,
            "工作内容",
            ttk.Entry(body, textvariable=self.work_var),
            tooltip="如「节目编排、场地布置…」；留空则使用模板默认写法。",
        )
        self.issue_field = DateField(body, label="落款日期", width=12)
        row = self._add_field(
            body,
            row,
            "落款日期 *",
            self.issue_field,
            tooltip="一般填活动结束后几天的日期。",
        )

        # 让表单里的所有控件都能用滚轮滚动
        scroll.bind_wheel_tree()

    def _add_field(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        widget: tk.Widget,
        hint: str = "",
        tooltip: str = "",
    ) -> int:
        """往表单里加一行「标签 + 控件」，说明文字优先用悬停提示以节省高度。"""
        label_widget = ttk.Label(parent, text=label, anchor="ne", justify="right")
        label_widget.grid(row=row, column=0, sticky="ne", padx=(0, 10), pady=(4, 2))
        widget.grid(row=row, column=1, sticky="ew", pady=(4, 2))
        if tooltip:
            Tooltip(widget, tooltip)
            Tooltip(label_widget, tooltip)
        next_row = row + 1
        if hint:
            ttk.Label(parent, text=hint, style="Hint.TLabel", anchor="w").grid(
                row=next_row, column=1, sticky="w", pady=(0, 2)
            )
            next_row += 1
        return next_row

    def _text_font(self) -> tuple:
        try:
            base = tkfont.nametofont("TkDefaultFont")
            return (base.cget("family"), base.cget("size"))
        except Exception:
            return ("Microsoft YaHei UI", 10)

    def _build_roster(self, container: ttk.Labelframe) -> None:
        container.columnconfigure(0, weight=1)
        container.rowconfigure(1, weight=1)

        top = ttk.Frame(container)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(
            top,
            text="按分组维护名单；留空的分组不会写入文档。",
            style="Hint.TLabel",
        ).pack(side="left")
        ttk.Button(
            top, text="从源文件重新识别", style="Small.TButton", command=self._on_reload_roster
        ).pack(side="right")

        self.roster_nb = ttk.Notebook(container)
        self.roster_nb.grid(row=1, column=0, sticky="nsew")
        self.tables: Dict[str, PeopleTable] = {}
        for title in GROUP_TITLES:
            tab = ttk.Frame(self.roster_nb, padding=(4, 6))
            tab.columnconfigure(0, weight=1)
            tab.rowconfigure(0, weight=1)
            table = PeopleTable(tab, on_change=self._update_group_titles)
            table.grid(row=0, column=0, sticky="nsew")
            self.roster_nb.add(tab, text=title)
            self.tables[title] = table

        ttk.Label(
            container,
            text="双击单元格编辑，回车确认；Ctrl+V 可粘贴 Excel 名单。",
            style="Hint.TLabel",
        ).grid(row=2, column=0, sticky="w", pady=(6, 0))

    # ---------- 设置页 ---------- #
    def _build_settings_page(self) -> None:
        page = self.page_settings
        page.columnconfigure(0, weight=1)

        options = ttk.Labelframe(page, text=" 生成选项 ", padding=(14, 10))
        options.grid(row=0, column=0, sticky="ew")
        ttk.Checkbutton(
            options,
            text="生成后同时导出 PDF（需要本机安装 Word，没有 Word 的电脑请勿勾选）",
            variable=self.auto_pdf_var,
            style="App.TCheckbutton",
        ).grid(row=0, column=0, sticky="w", pady=3)
        ttk.Checkbutton(
            options,
            text="按学院顺序 + 年级排序名单（只影响生成的文档，不改动表格顺序）",
            variable=self.sort_var,
            style="App.TCheckbutton",
        ).grid(row=1, column=0, sticky="w", pady=3)

        order_box = ttk.Labelframe(page, text=" 学院顺序清单 ", padding=(14, 10))
        order_box.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        page.rowconfigure(1, weight=1)
        order_box.columnconfigure(0, weight=1)
        order_box.rowconfigure(1, weight=1)
        ttk.Label(
            order_box,
            text="每行一个学院，排序时按这里的先后顺序；未列出的学院排在最后。",
            style="Hint.TLabel",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))

        text_frame = ttk.Frame(order_box)
        text_frame.grid(row=1, column=0, columnspan=2, sticky="nsew")
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)
        self.college_text = tk.Text(
            text_frame,
            height=8,
            wrap="none",
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=theme.BORDER,
            highlightcolor=theme.PRIMARY,
            bg=theme.CARD,
            fg=theme.TEXT,
            insertbackground=theme.TEXT,
            font=self._text_font(),
            padx=6,
            pady=4,
        )
        self.college_text.grid(row=0, column=0, sticky="nsew")
        order_scroll = ttk.Scrollbar(text_frame, orient="vertical", command=self.college_text.yview)
        order_scroll.grid(row=0, column=1, sticky="ns")
        self.college_text.configure(yscrollcommand=order_scroll.set)

        buttons = ttk.Frame(order_box)
        buttons.grid(row=2, column=0, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Button(buttons, text="保存设置", style="Accent.TButton", command=self._on_save_settings).pack(side="left")
        ttk.Button(buttons, text="恢复默认", command=self._on_reset_settings).pack(side="left", padx=(8, 0))

        info_box = ttk.Labelframe(page, text=" 文件位置 ", padding=(14, 10))
        info_box.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        info_box.columnconfigure(1, weight=1)
        ttk.Label(info_box, text="内置模板").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.template_path_label = ttk.Label(info_box, text="—", style="Hint.TLabel")
        self.template_path_label.grid(row=0, column=1, columnspan=2, sticky="w")
        ttk.Label(info_box, text="设置存储").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(6, 0))
        ttk.Label(
            info_box,
            text=r"保存在 %APPDATA%\活动证明生成器\config.json，下次启动自动读取",
            style="Hint.TLabel",
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(6, 0))

    # ---------- 帮助页 ---------- #
    def _build_help_page(self) -> None:
        page = self.page_help
        page.columnconfigure(0, weight=1)
        page.rowconfigure(0, weight=1)
        text = tk.Text(
            page,
            wrap="word",
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=theme.BORDER,
            bg=theme.CARD,
            fg=theme.TEXT,
            font=self._text_font(),
            padx=12,
            pady=10,
        )
        text.grid(row=0, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(page, orient="vertical", command=text.yview)
        scroll.grid(row=0, column=1, sticky="ns")
        text.configure(yscrollcommand=scroll.set)
        text.insert("1.0", _HELP_TEXT)
        text.configure(state="disabled")

        bar = ttk.Frame(page)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        ttk.Button(bar, text="查看使用说明文档", command=self._on_open_manual).pack(side="left")
        if not getattr(sys, "frozen", False):
            ttk.Button(bar, text="填入演示数据（开发调试）", command=self.fill_demo).pack(side="left", padx=(8, 0))

    # ---------- 底部动作栏 / 状态栏 ---------- #
    def _build_action_bar(self) -> None:
        bar = ttk.Frame(self.root, padding=(14, 4, 14, 6))
        bar.grid(row=2, column=0, sticky="ew")
        bar.columnconfigure(1, weight=1)

        left = ttk.Frame(bar)
        left.grid(row=0, column=0, sticky="w")
        self.check_btn = ttk.Button(left, text="检查数据 (F5)", command=self._on_check)
        self.check_btn.pack(side="left")
        self.generate_btn = ttk.Button(
            left, text="生成文档 (Ctrl+Enter)", style="Accent.TButton", command=self._on_generate
        )
        self.generate_btn.pack(side="left", padx=(8, 0))

        middle = ttk.Frame(bar)
        middle.grid(row=0, column=1)
        ttk.Checkbutton(middle, text="同时导出 PDF", variable=self.pdf_var, style="App.TCheckbutton").pack()

        right = ttk.Frame(bar)
        right.grid(row=0, column=2, sticky="e")
        self.open_file_btn = ttk.Button(
            right, text="打开文件", command=self._on_open_file, state="disabled"
        )
        self.open_file_btn.pack(side="left")
        self.open_folder_btn = ttk.Button(
            right, text="打开文件夹", command=self._on_open_folder, state="disabled"
        )
        self.open_folder_btn.pack(side="left", padx=(8, 0))

    def _build_status_bar(self) -> None:
        bar = ttk.Frame(self.root, style="Status.TFrame", padding=(14, 5))
        bar.grid(row=3, column=0, sticky="ew", columnspan=1)
        bar.columnconfigure(0, weight=1)
        self.status_label = ttk.Label(bar, textvariable=self.status_var, style="Status.TLabel", anchor="w")
        self.status_label.grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(bar, mode="indeterminate", length=180)
        self.progress.grid(row=0, column=1, sticky="e")
        self.progress.grid_remove()

    # ------------------------------------------------------------------ #
    # 初始状态 / 设置同步
    # ------------------------------------------------------------------ #
    def _apply_settings_to_ui(self) -> None:
        settings = self.settings
        self.sort_var.set(bool(settings.get("sort_people", False)))
        self.auto_pdf_var.set(bool(settings.get("auto_pdf", False)))
        self.pdf_var.set(self.auto_pdf_var.get())
        order = settings.get("college_order") or []
        if isinstance(order, list):
            self._set_college_order([str(x) for x in order])
        self._refresh_setting_labels()

    def _init_default_state(self) -> None:
        if not self.template_var.get() and self._builtin_template:
            self.template_var.set(self._builtin_template)
        self._refresh_template_display()
        if not self.output_var.get():
            self.output_var.set(os.path.join(self._output_dir, "活动证明.docx"))
        self._sync_output_dir_from(self.output_var.get())
        self._update_group_titles()
        if not self._builtin_template:
            self._set_status("提示：没有找到内置模板 assets/template.docx，请手动选择模板文件。", "warn")

    def _refresh_setting_labels(self) -> None:
        if self._builtin_template:
            self.template_path_label.configure(text="程序自带（已打包在程序内部，无需单独保存）")
        else:
            self.template_path_label.configure(text="未找到内置模板，请手动选择模板文件")
        self._sync_output_dir_from(self.output_var.get())

    def _sync_output_dir_from(self, path: str) -> None:
        folder = os.path.dirname((path or "").strip())
        if folder and os.path.isdir(folder):
            self._output_dir = folder

    def _set_college_order(self, lines: List[str]) -> None:
        self.college_text.delete("1.0", "end")
        self.college_text.insert("1.0", "\n".join(lines))

    def _get_college_order(self) -> List[str]:
        raw = self.college_text.get("1.0", "end")
        return [line.strip() for line in raw.splitlines() if line.strip()]

    def _ui_to_settings(self) -> dict:
        source = self.source_var.get().strip()
        output = self.output_var.get().strip()
        return {
            "auto_pdf": bool(self.auto_pdf_var.get()),
            "sort_people": bool(self.sort_var.get()),
            "college_order": self._get_college_order(),
            "last_input_dir": os.path.dirname(source)
            if source
            else str(self.settings.get("last_input_dir") or ""),
            "last_output_dir": os.path.dirname(output)
            if output
            else str(self.settings.get("last_output_dir") or ""),
        }

    def _save_settings(self, *, quiet: bool = True) -> bool:
        try:
            save_settings(self._ui_to_settings())
            self.settings = load_settings()
            self._refresh_setting_labels()
        except Exception as exc:  # save_settings 本身是静默的，这里兜底
            support.log_exception(exc, "save_settings")
            if not quiet:
                dialogs.error(self.root, "设置保存失败", support.describe_exception(exc, "保存设置"))
            return False
        return True

    # ------------------------------------------------------------------ #
    # 文件选择与源文件识别
    # ------------------------------------------------------------------ #
    def _on_pick_source(self) -> None:
        initial = support.normalize_dir(str(self.settings.get("last_input_dir") or ""), support.desktop_dir())
        path = filedialog.askopenfilename(
            parent=self.root,
            title="选择活动信息源文件",
            initialdir=initial,
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.source_var.set(path)
        self.settings["last_input_dir"] = os.path.dirname(path)
        self._load_source()

    def _on_reload_source(self) -> None:
        self._load_source()

    def _load_source(self) -> None:
        """读取源文件并回填界面；所有失败都转成中文提示。"""
        path = self.source_var.get().strip().strip('"')
        if not path:
            dialogs.info(
                self.root,
                "还没有选择源文件",
                "请先点「浏览…」选择包含活动信息的 .docx 文件。\n\n"
                "如果手上没有源文件，也可以直接在左边表单手动填写，右侧表格手动录入名单。",
            )
            return
        if not os.path.isfile(path):
            dialogs.error(self.root, "找不到源文件", f"文件不存在或已被移动：\n{path}")
            return

        self._set_busy(True, "正在识别源文件，请稍候…")
        try:
            data = parse_source(path)
        except CertError as exc:
            dialogs.error(self.root, "源文件识别失败", str(exc))
            return
        except Exception as exc:
            support.log_exception(exc, "parse_source")
            dialogs.error(self.root, "源文件识别失败", support.describe_exception(exc, "识别源文件"))
            return
        finally:
            self._set_busy(False)

        self._apply_data(data)
        self._warnings = list(data.warnings or [])
        counts = "、".join(f"{g.title} {len(g.people)} 人" for g in data.groups if g.people)
        self._set_status(
            f"已识别源文件：{counts or '未识别到名单'}。请核对表单内容后生成。",
            "ok",
        )
        self._update_notice_after_load()
        if self._warnings:
            dialogs.show_warnings(self.root, self._warnings)

    def _apply_data(self, data: CertData) -> None:
        """把 CertData 填入表单与三个分组表格。"""
        self.club_var.set(data.club or "")
        self.activity_var.set(data.activity or "")
        self.start_field.set_iso(data.start_date or "")
        self.end_field.set_iso(data.end_date or "")
        self.issue_field.set_iso(data.issue_date or "")
        self.leaders_var.set(data.leaders or "")
        self.work_var.set(data.work_items or "")
        self._set_purpose(data.purpose or "")
        for title in GROUP_TITLES:
            group = data.group(title)
            rows = [[p.college, p.major_class, p.name, p.sid] for p in group.people] if group else []
            self.tables[title].set_rows(rows)
        self._warnings = list(data.warnings or [])
        self._suggest_output_path()
        self._update_group_titles()
        self._select_first_nonempty_group()

    def _set_purpose(self, text: str) -> None:
        self.purpose_text.delete("1.0", "end")
        if text:
            self.purpose_text.insert("1.0", text)

    def _get_purpose(self) -> str:
        return self.purpose_text.get("1.0", "end").strip()

    def _select_first_nonempty_group(self) -> None:
        """默认选中第一个有人的分组：避免停在 0 人的空页签上，让人误以为名单没读进来。"""
        try:
            for index, title in enumerate(GROUP_TITLES):
                if self.tables.get(title) and self.tables[title].count() > 0:
                    self.roster_nb.select(index)
                    return
            self.roster_nb.select(0)
        except Exception:
            pass

    def _update_group_titles(self) -> None:
        """在分组选项卡标题上显示人数，让人一眼看出哪个分组是空的。"""
        try:
            total = 0
            for tab_id, title in zip(self.roster_nb.tabs(), GROUP_TITLES):
                count = self.tables[title].count() if title in self.tables else 0
                total += count
                self.roster_nb.tab(tab_id, text=f"{title}（{count}）")
            # 名单本来是空的、现在补上了，就把“请手动添加人员”的提示收掉
            if total and self._notice_kind == "load" and not self._notice_detail:
                self._clear_notice()
        except Exception:
            pass

    def _on_activity_changed(self, *_args) -> None:
        """活动名变了就把默认输出文件名同步成「活动名-活动证明.docx」，避免互相覆盖。"""
        if self._output_manual:
            return
        current = self.output_var.get().strip()
        folder = os.path.dirname(current) if current else (self._output_dir or support.desktop_dir())
        if not folder or not os.path.isdir(folder):
            folder = self._output_dir or support.desktop_dir()
        self.output_var.set(os.path.join(folder, self._default_filename()))

    def _suggest_output_path(self) -> None:
        """按活动名称推荐一个输出文件名，目录沿用上次输出目录。"""
        self._output_manual = False
        activity = self.activity_var.get().strip()
        club = self.club_var.get().strip()
        if activity:
            base = f"{activity}-活动证明"
        elif club:
            base = f"{club}-活动证明"
        else:
            base = "活动证明"
        filename = support.safe_filename(base) + ".docx"
        folder = self._output_dir or support.desktop_dir()
        self.output_var.set(os.path.join(folder, filename))

    def _on_pick_output(self) -> None:
        path = self._ask_output_path()
        if path:
            self.output_var.set(path)
            self._sync_output_dir_from(path)

    def _ask_output_path(self, initial_file: str = "") -> str:
        self._sync_output_dir_from(self.output_var.get())
        initial_dir = self._output_dir or support.desktop_dir()
        initial = initial_file or os.path.basename(self.output_var.get().strip()) or self._default_filename()
        path = filedialog.asksaveasfilename(
            parent=self.root,
            title="选择活动证明保存位置",
            initialdir=initial_dir,
            initialfile=initial,
            defaultextension=".docx",
            filetypes=[("Word 文档", "*.docx")],
        )
        if not path:
            return ""
        path = support.suffix_docx(path)
        self._sync_output_dir_from(path)
        self._output_manual = True
        return path

    def _default_filename(self) -> str:
        activity = self.activity_var.get().strip()
        return (support.safe_filename(f"{activity}-活动证明" if activity else "活动证明")) + ".docx"

    def _on_pick_template(self) -> None:
        current = self.template_var.get().strip()
        initial_dir = os.path.dirname(current) if current else support.desktop_dir()
        path = filedialog.askopenfilename(
            parent=self.root,
            title="选择模板文件",
            initialdir=initial_dir if os.path.isdir(initial_dir) else support.desktop_dir(),
            filetypes=[("Word 模板/文档", "*.docx *.dotx"), ("所有文件", "*.*")],
        )
        if not path:
            return
        self.template_var.set(path)
        self._refresh_template_display()
        self._set_status(f"已切换到自定义模板：{os.path.basename(path)}", "info")

    def _on_reset_template(self) -> None:
        if not self._builtin_template:
            dialogs.error(
                self.root,
                "找不到内置模板",
                "程序目录下没有 assets/template.docx，无法恢复内置模板。\n请手动选择模板文件。",
            )
            return
        self.template_var.set(self._builtin_template)
        self._refresh_template_display()
        self._set_status("已恢复使用内置模板。", "ok")

    # ---------- 模板显示 ---------- #
    def _refresh_template_display(self) -> None:
        """模板输入框里：内置模板显示成「内置模板（官方版）」，自定义才显示路径。"""
        real = self.template_var.get().strip()
        builtin = self._builtin_template
        same_as_builtin = bool(
            real
            and builtin
            and os.path.normcase(os.path.abspath(real)) == os.path.normcase(os.path.abspath(builtin))
        )
        if not real and builtin:
            self.template_var.set(builtin)
            same_as_builtin = True
        if same_as_builtin:
            self._template_is_builtin = True
            self.template_display_var.set(BUILTIN_TEMPLATE_LABEL)
        else:
            self._template_is_builtin = False
            self.template_display_var.set(real)

    def _on_template_entry_commit(self, _event=None) -> None:
        """用户手动改模板输入框后：认不出就退回「内置模板」，合法路径则采用。"""
        text = self.template_display_var.get().strip().strip('"')
        if not text or text == BUILTIN_TEMPLATE_LABEL:
            if self._builtin_template:
                self.template_var.set(self._builtin_template)
            self._refresh_template_display()
            return
        if os.path.isfile(text) and text.lower().endswith((".docx", ".dotx")):
            self.template_var.set(text)
            self._set_status(f"已切换到自定义模板：{os.path.basename(text)}", "info")
        else:
            self._set_status("模板文件不存在，已恢复为内置官方模板。", "warn")
        self._refresh_template_display()

    # ------------------------------------------------------------------ #
    # 数据收集
    # ------------------------------------------------------------------ #
    def _collect_data(self) -> CertData:
        """从界面收集数据；日期格式不对时抛 ValueError（中文消息）。"""
        groups: List[Group] = []
        for title in GROUP_TITLES:
            people = []
            for college, major, name, sid in self.tables[title].get_rows():
                person = Person(name=name.strip(), college=college.strip(), major_class=major.strip(), sid=sid.strip())
                if not person.is_empty():
                    people.append(person)
            if people:
                groups.append(Group(title=title, people=people))

        return CertData(
            club=self.club_var.get().strip(),
            activity=self.activity_var.get().strip(),
            start_date=self.start_field.get_iso(),
            end_date=self.end_field.get_iso(),
            purpose=self._get_purpose(),
            work_items=self.work_var.get().strip(),
            leaders=self.leaders_var.get().strip(),
            groups=groups,
            issue_date=self.issue_field.get_iso(),
            warnings=list(self._warnings),
            source_path=self.source_var.get().strip(),
        )

    def _safe_validate(self, data: CertData) -> List[str]:
        """调用引擎校验；引擎抛异常也要变成中文提示，不能崩。"""
        try:
            return list(validate(data) or [])
        except Exception as exc:
            support.log_exception(exc, "validate")
            return [f"检查过程中出现异常：{exc}"]

    # ------------------------------------------------------------------ #
    # 检查与生成
    # ------------------------------------------------------------------ #
    def _on_check(self) -> None:
        if self._busy or self._pdf_busy:
            return
        try:
            data = self._collect_data()
        except ValueError as exc:
            dialogs.error(self.root, "日期填写有误", str(exc))
            return
        problems = self._safe_validate(data)
        if problems:
            self._set_status(f"检查发现 {len(problems)} 个问题，见弹窗清单。", "warn")
            dialogs.show_problems(self.root, problems, title="检查结果", ok_text="知道了", single=True)
        else:
            self._set_status(f"检查通过：名单共 {data.total_people()} 人，可以生成文档。", "ok")
            dialogs.info(self.root, "检查通过", f"信息完整，可以生成。\n当前名单共 {data.total_people()} 人。")

    def _on_generate(self) -> None:
        if self._busy or self._pdf_busy:
            return
        try:
            data = self._collect_data()
        except ValueError as exc:
            dialogs.error(self.root, "日期填写有误", str(exc))
            return

        output = self._prepare_output_path()
        if not output:
            return
        if not self._check_template():
            return

        problems = self._safe_validate(data)
        if problems:
            self._set_status(f"发现问题 {len(problems)} 个，等待确认是否继续生成。", "warn")
            if not dialogs.show_problems(self.root, problems):
                self._set_status("已取消生成，请按清单修改后重试。", "warn")
                return

        want_pdf = bool(self.pdf_var.get())
        template = self.template_var.get().strip() or None
        self._set_busy(True, "正在生成 Word 文档，请稍候…")
        try:
            actual = render(data, output, template)
        except CertError as exc:
            dialogs.error(self.root, "生成失败", str(exc))
            self._set_status("生成失败，请查看提示后重试。", "error")
            return
        except Exception as exc:
            support.log_exception(exc, "render")
            dialogs.error(self.root, "生成失败", support.describe_exception(exc, "生成文档"))
            self._set_status("生成失败，请查看提示后重试。", "error")
            return
        finally:
            self._set_busy(False)

        actual = actual or output
        # ---- Word 文档已经成功：先落地结果，PDF 失败绝不影响它 ----
        self.last_docx = actual
        self.last_pdf = ""
        self.output_var.set(actual)
        self._sync_output_dir_from(actual)
        self.open_file_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")
        self._save_settings(quiet=True)
        self._set_status(f"Word 文档已生成：{actual}", "ok")
        self._clear_notice()

        lines = [f"文档：{actual}"]
        if want_pdf:
            lines.append("PDF：正在后台导出，完成后会再提示（可继续操作）")
        dialogs.info(
            self.root,
            "生成成功",
            f"活动证明已生成，名单共 {data.total_people()} 人。\n\n" + "\n".join(lines),
        )
        if want_pdf:
            self._start_pdf_export(actual)

    # ---------- PDF：后台线程导出 ---------- #
    def _start_pdf_export(self, docx_path: str) -> None:
        """在后台线程里调用 export_pdf()，避免 Word COM 卡住界面。

        引擎内部最多阻塞 60 秒（Word 启动慢 / 被杀毒软件拦截时），所以必须离开
        Tk 主线程。Tk 不是线程安全的，工作线程只往队列里放结果，绝不在线程里
        调用任何界面方法；主线程用 after() 轮询队列并更新界面。
        """
        if self._pdf_thread is not None and self._pdf_thread.is_alive():
            return
        self._pdf_docx = docx_path
        self._pdf_queue = queue.Queue()
        self._pdf_deadline = time.time() + 120  # 兜底：引擎自身 60 秒超时，这里再宽限 1 倍
        self._set_pdf_busy(True)
        result_queue = self._pdf_queue

        def worker() -> None:
            ok, payload = False, ""
            try:
                payload = export_pdf(docx_path)
                ok = True
            except CertError as exc:
                ok, payload = False, str(exc)
            except Exception as exc:  # 兜底，任何异常都不能让程序挂掉
                support.log_exception(exc, "export_pdf")
                ok, payload = False, support.describe_exception(exc, "导出 PDF")
            try:
                result_queue.put((ok, payload))
            except Exception:
                pass

        self._pdf_thread = threading.Thread(target=worker, name="certgen-pdf", daemon=True)
        self._pdf_thread.start()
        self.root.after(120, self._poll_pdf_result)

    def _poll_pdf_result(self) -> None:
        """主线程轮询 PDF 结果；工作线程不碰界面，避免 Tk 跨线程崩溃。"""
        if not self._pdf_busy:
            return
        try:
            ok, payload = self._pdf_queue.get_nowait()
        except queue.Empty:
            if time.time() > self._pdf_deadline:
                self._finish_pdf_export(False, "导出 PDF 超时（Word 可能被其他窗口占用）。")
                return
            self.root.after(150, self._poll_pdf_result)
            return
        self._finish_pdf_export(ok, payload)

    def _set_pdf_busy(self, busy: bool) -> None:
        self._pdf_busy = busy
        state = "disabled" if busy else "normal"
        try:
            self.generate_btn.configure(state=state)
            self.check_btn.configure(state=state)
        except Exception:
            pass
        try:
            if busy:
                self.progress.grid()
                self.progress.start(12)
                self._set_status("Word 文档已生成，正在后台导出 PDF（需要本机 Word）…", "info")
            else:
                self.progress.stop()
                self.progress.grid_remove()
        except Exception:
            pass

    def _finish_pdf_export(self, ok: bool, payload: str) -> None:
        """PDF 完成后回到主线程：成功给路径；失败只提示，不回收已生成的 docx。"""
        self._set_pdf_busy(False)
        docx = self._pdf_docx
        if ok and payload and os.path.isfile(payload):
            self.last_pdf = payload
            self.open_folder_btn.configure(state="normal")
            self._set_status(f"PDF 已导出：{payload}", "ok")
            dialogs.info(
                self.root,
                "PDF 导出完成",
                f"PDF 已导出：{NL}{payload}{NL}{NL}Word 文档：{NL}{docx}",
            )
            return
        message = payload or "本机没有可用的 Microsoft Word，无法自动导出 PDF。"
        self._set_status("PDF 导出失败，Word 文档不受影响。", "warn")
        dialogs.error(
            self.root,
            "PDF 未导出",
            f"{message}{NL}{NL}文档已生成，可打开后手动另存为 PDF：{NL}{docx}",
        )

    def _prepare_output_path(self) -> str:
        """确认输出路径：补 .docx、建目录、已存在时二次确认。"""
        output = support.suffix_docx(self.output_var.get())
        if not output:
            output = self._ask_output_path()
            if not output:
                self._set_status("已取消：没有选择输出位置。", "warn")
                return ""
        folder = os.path.dirname(output)
        if folder:
            try:
                os.makedirs(folder, exist_ok=True)
            except OSError as exc:
                dialogs.error(
                    self.root,
                    "输出位置不可用",
                    f"无法创建输出目录：\n{folder}\n\n{exc}",
                )
                return ""
        if os.path.exists(output):
            if not dialogs.confirm(
                self.root,
                "文件已存在",
                f"这个文件已经存在，要覆盖吗？\n{output}",
                ok_text="覆盖",
                cancel_text="换个名字",
            ):
                new_path = self._ask_output_path(initial_file=os.path.basename(output))
                if not new_path:
                    return ""
                output = new_path
        self.output_var.set(output)
        return output

    def _check_template(self) -> bool:
        path = self.template_var.get().strip()
        if not path:
            self.template_var.set(self._builtin_template)
            return True
        if not os.path.isfile(path):
            dialogs.error(
                self.root,
                "模板不可用",
                f"找不到模板文件：\n{path}\n\n请点「恢复内置」使用自带模板，或重新选择模板文件。",
            )
            return False
        return True

    # ------------------------------------------------------------------ #
    # 生成后操作
    # ------------------------------------------------------------------ #
    def _on_open_file(self) -> None:
        target = self.last_docx or ""
        if not target or not os.path.isfile(target):
            dialogs.error(self.root, "还没有可打开的文件", "请先生成一份活动证明。")
            return
        try:
            support.open_file(target)
        except Exception as exc:
            dialogs.error(self.root, "打开文件失败", support.describe_exception(exc, "打开文件"))

    def _on_open_folder(self) -> None:
        target = self.last_docx or self.last_pdf or self.output_var.get().strip()
        if not target:
            dialogs.error(self.root, "还没有可打开的位置", "请先生成一份活动证明。")
            return
        try:
            support.open_folder_for(target)
        except Exception as exc:
            dialogs.error(self.root, "打开文件夹失败", support.describe_exception(exc, "打开文件夹"))

    # ------------------------------------------------------------------ #
    # 设置页动作
    # ------------------------------------------------------------------ #
    def _on_save_settings(self) -> None:
        if self._save_settings(quiet=False):
            self.pdf_var.set(self.auto_pdf_var.get())
            self._set_status("设置已保存，下次启动自动生效。", "ok")
            dialogs.info(self.root, "设置已保存", "设置已保存，下次启动自动生效。")

    def _on_reset_settings(self) -> None:
        if not dialogs.confirm(
            self.root,
            "恢复默认设置",
            "将关闭排序、清空学院顺序清单，并恢复“生成后自动导出 PDF”。\n确定恢复吗？",
            ok_text="恢复默认",
        ):
            return
        self.sort_var.set(False)
        self.auto_pdf_var.set(False)
        self.pdf_var.set(False)
        self._set_college_order([])
        self._set_status("已恢复默认设置，点击「保存设置」后生效。", "info")

    # ------------------------------------------------------------------ #
    # 其它动作
    # ------------------------------------------------------------------ #
    def _on_clear_form(self) -> None:
        if not dialogs.confirm(
            self.root,
            "清空表单",
            "将清空基本信息与三个分组的全部名单，确定要清空吗？",
            ok_text="清空",
        ):
            return
        for var in (self.club_var, self.activity_var, self.leaders_var, self.work_var):
            var.set("")
        self.start_field.clear()
        self.end_field.clear()
        self.issue_field.clear()
        self._set_purpose("")
        for table in self.tables.values():
            table.set_rows([])
        self.source_var.set("")
        self._warnings = []
        self._clear_notice()
        self._update_group_titles()
        self._set_status("表单已清空，可以重新填写。", "info")

    def _on_reload_roster(self) -> None:
        total = sum(table.count() for table in self.tables.values())
        if total and not dialogs.confirm(
            self.root,
            "重新识别名单",
            "重新从源文件识别会用源文件里的名单覆盖当前三个分组的内容。\n确定继续吗？",
            ok_text="重新识别",
        ):
            return
        self._load_source()

    def _show_about(self) -> None:
        dialogs.info(
            self.root,
            "关于",
            f"{theme.APP_TITLE} v{theme.APP_VERSION}\n\n"
            "用途：把社团活动信息套用学校官方模板，生成格式规范的活动证明 Word 文档，"
            "并可按需导出 PDF。\n\n"
            "本程序只在本机运行，不联网、不上传任何数据。",
        )

    def _on_open_manual(self) -> None:
        path = support.manual_path()
        if not path or not os.path.isfile(path):
            dialogs.info(
                self.root,
                "使用说明",
                "没有找到 docs/使用说明.md。\n\n可以查看本页的「使用帮助」文字版说明。",
            )
            return
        try:
            support.open_file(path)
        except Exception as exc:
            dialogs.error(self.root, "打开说明失败", support.describe_exception(exc, "打开使用说明"))

    def fill_demo(self) -> None:
        """填入演示数据（开发调试用，不依赖源文件）。"""
        try:
            from tests.demo_data import demo_cert  # type: ignore

            data = demo_cert()
        except Exception as exc:
            dialogs.error(
                self.root,
                "无法载入演示数据",
                f"开发用的演示数据不可用（打包后不包含）：\n{exc}",
            )
            return
        self._apply_data(data)
        self._clear_notice()
        self._set_status("已填入演示数据，可直接点「生成文档」联调。", "ok")

    # ------------------------------------------------------------------ #
    # 状态栏 / 忙碌态 / 快捷键
    # ------------------------------------------------------------------ #
    def _set_status(self, message: str, level: str = "info") -> None:
        colors = {
            "info": theme.MUTED,
            "ok": theme.OK,
            "warn": theme.WARN,
            "error": theme.ERROR,
        }
        self.status_var.set(message)
        try:
            self.status_label.configure(foreground=colors.get(level, theme.MUTED))
        except Exception:
            pass

    def _set_busy(self, busy: bool, message: str = "") -> None:
        """进入/退出忙碌态：禁用按钮、显示进度条、切换光标。"""
        self._busy = busy
        state = "disabled" if busy else "normal"
        try:
            self.check_btn.configure(state=state)
            self.generate_btn.configure(state=state)
        except Exception:
            pass
        try:
            self.root.configure(cursor="watch" if busy else "")
        except Exception:
            pass
        try:
            if busy:
                self.progress.grid()
                self.progress.start(12)
                if message:
                    self._set_status(message, "info")
            else:
                self.progress.stop()
                self.progress.grid_remove()
        except Exception:
            pass
        try:
            self.root.update_idletasks()
        except Exception:
            pass

    def _bind_shortcuts(self) -> None:
        self.root.bind("<Control-Return>", self._shortcut_generate)
        self.root.bind("<F5>", lambda _e: (self._on_check(), "break")[1])
        self.root.bind("<Control-o>", lambda _e: (self._on_pick_source(), "break")[1])

    def _shortcut_generate(self, _event=None):
        # 在「活动目的」多行输入框里 Ctrl+Enter 应该换行，而不是触发生成
        try:
            focus = self.root.focus_get()
        except Exception:
            focus = None
        if isinstance(focus, tk.Text):
            return None
        self._on_generate()
        return "break"

    def _on_close(self) -> None:
        try:
            self._save_settings(quiet=True)
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    # ------------------------------------------------------------------ #
    # 未捕获异常兜底
    # ------------------------------------------------------------------ #
    def report_callback_exception(self, exc_type, exc_value, exc_tb) -> None:
        """Tkinter 回调里未捕获的异常统一转成中文弹窗（不显示 traceback）。"""
        import traceback

        try:
            detail = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
            path = os.path.join(
                __import__("tempfile").gettempdir(), "certgen-error.log"
            )
            with open(path, "a", encoding="utf-8") as handle:
                handle.write("\n===== 界面回调异常 =====\n" + detail)
        except Exception:
            path = ""
        try:
            dialogs.error(
                self.root,
                "操作没有完成",
                "界面在处理这一步时遇到了意外问题，本次操作已中止，程序可以继续使用。\n\n"
                f"{exc_value}\n"
                + (f"\n详细信息已记录到：{path}" if path else ""),
            )
        except Exception:
            pass


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #
def run(demo: bool = False) -> int:
    """启动图形界面，返回进程退出码。"""
    theme.enable_dpi_awareness()
    try:
        root = tk.Tk()
    except Exception as exc:
        _report_startup_failure(exc)
        return 1
    try:
        theme.fit_scaling(root)
        theme.apply_theme(root)
        app = CertGenApp(root)
        root.report_callback_exception = app.report_callback_exception
        if demo:
            app.fill_demo()
        root.mainloop()
        return 0
    except Exception as exc:
        support.log_exception(exc, "启动界面")
        _report_startup_failure(exc)
        return 1


def _report_startup_failure(exc: BaseException) -> None:
    """界面都起不来时的最后一道中文提示。"""
    message = f"程序启动失败：{exc}\n\n详细信息已写入临时目录的 certgen-error.log。"
    try:
        from tkinter import messagebox

        messagebox.showerror("活动证明生成器 · 启动失败", message)
        return
    except Exception:
        pass
    try:
        sys.stderr.write(message + "\n")
    except Exception:
        pass
