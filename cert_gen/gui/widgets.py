# -*- coding: utf-8 -*-
"""可复用的界面控件：日期输入（带日历）、可滚动容器、可编辑名单表格。"""
from __future__ import annotations

import calendar
import datetime as _dt
import re
import tkinter as tk
from tkinter import ttk
from typing import Callable, Iterable, List, Optional, Sequence

from . import paste, theme

# --------------------------------------------------------------------------- #
# 日期工具
# --------------------------------------------------------------------------- #
_ISO_RE = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$")
_FLEX_RE = re.compile(r"^(\d{4})\s*[年./\-]\s*(\d{1,2})\s*[月./\-]\s*(\d{1,2})\s*日?$")
_COMPACT_RE = re.compile(r"^(\d{4})(\d{2})(\d{2})$")


def parse_date_text(text: str) -> str:
    """把用户输入的日期文本转成 YYYY-MM-DD；空串返回空串；识别失败抛 ValueError。"""
    raw = (text or "").strip()
    if not raw:
        return ""
    for pattern in (_ISO_RE, _FLEX_RE, _COMPACT_RE):
        m = pattern.match(raw)
        if not m:
            continue
        try:
            d = _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            raise ValueError(f"「{raw}」不是一个存在的日期，请重新选择。") from None
        return d.isoformat()
    raise ValueError(f"「{raw}」无法识别为日期，请按 2026-11-10 或 2026年11月10日 填写。")


def iso_to_display(iso: str) -> str:
    """YYYY-MM-DD → 2026年11月10日（界面显示用）。"""
    try:
        d = _dt.date.fromisoformat(iso)
    except Exception:
        return ""
    return f"{d.year}年{d.month}月{d.day}日"


def date_to_iso(value: Optional[_dt.date]) -> str:
    return value.isoformat() if value else ""


class _CalendarPopup(tk.Toplevel):
    """轻量日历弹窗：点日期回填，支持切换年月。"""

    def __init__(self, master: tk.Misc, anchor: tk.Misc, initial: Optional[_dt.date]):
        super().__init__(master)
        self.withdraw()
        self.title("选择日期")
        self.resizable(False, False)
        self.configure(bg=theme.CARD)
        self.result: Optional[str] = None
        today = _dt.date.today()
        base = initial or today
        self._year = base.year
        self._month = base.month
        self._selected = initial
        self._today = today

        wrap = tk.Frame(self, bg=theme.CARD, padx=10, pady=8)
        wrap.pack(fill="both", expand=True)

        head = tk.Frame(wrap, bg=theme.CARD)
        head.pack(fill="x", pady=(0, 6))
        self._mk_nav(head, "«", -12).pack(side="left")
        self._mk_nav(head, "‹", -1).pack(side="left")
        self._title = tk.Label(
            head, bg=theme.CARD, fg=theme.TEXT, font=(self._font_family(), 11, "bold")
        )
        self._title.pack(side="left", expand=True)
        self._mk_nav(head, "›", 1).pack(side="right")
        self._mk_nav(head, "»", 12).pack(side="right")

        grid = tk.Frame(wrap, bg=theme.CARD)
        grid.pack()
        for col, text in enumerate(("一", "二", "三", "四", "五", "六", "日")):
            tk.Label(
                grid,
                text=text,
                width=4,
                bg=theme.CARD,
                fg=theme.MUTED,
                font=(self._font_family(), 9),
            ).grid(row=0, column=col, pady=(0, 2))

        self._grid = grid
        self._render_month()

        foot = tk.Frame(wrap, bg=theme.CARD)
        foot.pack(fill="x", pady=(8, 0))
        tk.Button(
            foot, text="今天", command=self._pick_today, relief="flat", bd=0,
            bg="#EDF1F8", fg=theme.PRIMARY, activebackground="#DCE6F4",
            padx=10, pady=2, font=(self._font_family(), 9),
        ).pack(side="left")
        tk.Button(
            foot, text="清除", command=self._clear, relief="flat", bd=0,
            bg="#EDF1F8", fg=theme.MUTED, activebackground="#DCE6F4",
            padx=10, pady=2, font=(self._font_family(), 9),
        ).pack(side="left", padx=6)
        tk.Button(
            foot, text="取消", command=self.destroy, relief="flat", bd=0,
            bg="#EDF1F8", fg=theme.MUTED, activebackground="#DCE6F4",
            padx=10, pady=2, font=(self._font_family(), 9),
        ).pack(side="right")

        self.bind("<Escape>", lambda _e: self.destroy())
        self._place_near(anchor)
        self.transient(master.winfo_toplevel())
        self.grab_set()
        self.focus_force()

    # -- 内部 -- #
    def _font_family(self) -> str:
        try:
            from tkinter import font as tkfont

            return tkfont.nametofont("TkDefaultFont").cget("family")
        except Exception:
            return "Microsoft YaHei UI"

    def _mk_nav(self, parent: tk.Misc, text: str, delta: int) -> tk.Button:
        return tk.Button(
            parent,
            text=text,
            width=2,
            relief="flat",
            bd=0,
            bg=theme.CARD,
            fg=theme.PRIMARY,
            activebackground="#DCE6F4",
            command=lambda: self._shift(delta),
            font=(self._font_family(), 10, "bold"),
        )

    def _shift(self, delta: int) -> None:
        if delta in (-1, 1):
            month = self._month + delta
            year = self._year + (month - 1) // 12
            month = (month - 1) % 12 + 1
        else:
            year = self._year + delta
            month = self._month
        if 1900 <= year <= 2200:
            self._year, self._month = year, month
            self._render_month()

    def _render_month(self) -> None:
        self._title.configure(text=f"{self._year} 年 {self._month} 月")
        for child in list(self._grid.grid_slaves()):
            if int(child.grid_info().get("row", 0)) > 0:
                child.destroy()
        weeks = calendar.Calendar(firstweekday=0).monthdayscalendar(self._year, self._month)
        for r, week in enumerate(weeks, start=1):
            for c, day in enumerate(week):
                if day == 0:
                    tk.Label(self._grid, text="", width=4, bg=theme.CARD).grid(row=r, column=c, pady=1)
                    continue
                current = _dt.date(self._year, self._month, day)
                is_selected = self._selected == current
                is_today = self._today == current
                bg = theme.PRIMARY if is_selected else theme.CARD
                fg = "#FFFFFF" if is_selected else (
                    theme.PRIMARY if is_today else theme.TEXT
                )
                btn = tk.Button(
                    self._grid,
                    text=str(day),
                    width=4,
                    relief="flat",
                    bd=0,
                    bg=bg,
                    fg=fg,
                    activebackground="#DCE6F4",
                    activeforeground=theme.PRIMARY,
                    font=(self._font_family(), 10),
                    command=lambda d=current: self._pick(d),
                )
                btn.grid(row=r, column=c, padx=1, pady=1)

    def _pick(self, value: _dt.date) -> None:
        self.result = value.isoformat()
        self.destroy()

    def _pick_today(self) -> None:
        self._pick(self._today)

    def _clear(self) -> None:
        self.result = ""
        self.destroy()

    def _place_near(self, anchor: tk.Misc) -> None:
        self.update_idletasks()
        width = self.winfo_reqwidth()
        height = self.winfo_reqheight()
        try:
            x = anchor.winfo_rootx()
            y = anchor.winfo_rooty() + anchor.winfo_height() + 2
            screen_h = self.winfo_screenheight()
            if y + height > screen_h - 10:
                y = max(0, anchor.winfo_rooty() - height - 2)
            # 避免弹出到屏幕右侧之外
            screen_w = self.winfo_screenwidth()
            if x + width > screen_w - 10:
                x = max(0, screen_w - width - 10)
        except Exception:
            x = y = 100
        self.geometry(f"+{x}+{y}")
        self.deiconify()


class DateField(ttk.Frame):
    """日期输入框：显示“2026年11月10日”，对外提供 YYYY-MM-DD 字符串。"""

    def __init__(self, master: tk.Misc, *, label: str = "日期", width: int = 16, **kw):
        super().__init__(master, **kw)
        self.label = label
        self.var = tk.StringVar()
        self._iso = ""
        self.entry = ttk.Entry(self, textvariable=self.var, width=width)
        self.entry.grid(row=0, column=0, sticky="ew")
        self.btn = ttk.Button(self, text="▾", width=3, style="Small.TButton", command=self.open_picker)
        self.btn.grid(row=0, column=1, padx=(4, 0))
        self.columnconfigure(0, weight=1)
        self.entry.bind("<FocusOut>", self._on_focus_out)
        self.entry.bind("<Return>", self._on_focus_out)
        self.entry.bind("<Down>", lambda _e: self.open_picker())

    # -- 对外接口 -- #
    def get_iso(self) -> str:
        """返回 YYYY-MM-DD；文本无法识别时抛 ValueError（中文消息）。"""
        try:
            self._iso = parse_date_text(self.var.get())
        except ValueError as exc:
            raise ValueError(f"「{self.label}」{exc}") from None
        return self._iso

    def set_iso(self, iso: str) -> None:
        iso = (iso or "").strip()
        self._iso = iso
        self.var.set(iso_to_display(iso) if iso else "")

    def clear(self) -> None:
        self._iso = ""
        self.var.set("")

    def open_picker(self) -> None:
        try:
            initial = _dt.date.fromisoformat(self._iso) if self._iso else (
                _dt.date.fromisoformat(parse_date_text(self.var.get()))
                if self.var.get().strip()
                else None
            )
        except Exception:
            initial = None
        popup = _CalendarPopup(self.winfo_toplevel(), self.entry, initial)
        self.wait_window(popup)
        if popup.result is None:
            return  # 用户点了取消
        self.set_iso(popup.result)

    # -- 内部 -- #
    def _on_focus_out(self, _event=None) -> None:
        text = self.var.get().strip()
        if not text:
            self._iso = ""
            return
        try:
            self.set_iso(parse_date_text(text))
        except ValueError:
            # 保留用户原文，等点“检查/生成”时再统一提示，避免边打字边弹错
            pass


class ScrollFrame(ttk.Frame):
    """垂直滚动容器：内容放在 .body 里，鼠标进入时接管滚轮。"""

    def __init__(self, master: tk.Misc, *, bg: str = theme.BG, **kw):
        super().__init__(master, **kw)
        self.canvas = tk.Canvas(self, highlightthickness=0, bg=bg, bd=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.body = ttk.Frame(self.canvas)
        self._win = self.canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.body.bind("<Configure>", self._on_body_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)
        self._bind_wheel(self.canvas)
        self._bind_wheel(self.body)
        for child in self.body.winfo_children():
            self._bind_wheel(child)

    def _on_body_configure(self, _event=None) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self._sync_scrollbar()

    def _on_canvas_configure(self, event) -> None:
        self.canvas.itemconfigure(self._win, width=event.width)
        self._sync_scrollbar()

    def _sync_scrollbar(self) -> None:
        """内容放得下时把滚动条收起来，界面更干净（内容超高才显示）。"""
        try:
            need = self.body.winfo_reqheight() > self.canvas.winfo_height() + 2
        except Exception:
            return
        try:
            if need:
                self.vsb.grid(row=0, column=1, sticky="ns")
            else:
                self.vsb.grid_remove()
        except Exception:
            pass

    def _bind_wheel(self, widget: tk.Misc) -> None:
        widget.bind("<Enter>", self._wheel_on, add="+")
        widget.bind("<Leave>", self._wheel_off, add="+")

    def bind_wheel_tree(self) -> None:
        """给已经放进 body 的所有子控件补上滚轮绑定（构建完表单后调用）。"""
        self._bind_wheel(self.body)
        stack = list(self.body.winfo_children())
        while stack:
            widget = stack.pop()
            self._bind_wheel(widget)
            stack.extend(widget.winfo_children())

    def _wheel_on(self, _event=None) -> None:
        self.canvas.bind_all("<MouseWheel>", self._on_wheel)

    def _wheel_off(self, _event=None) -> None:
        self.canvas.unbind_all("<MouseWheel>")

    def _on_wheel(self, event) -> None:
        try:
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass


class Tooltip:
    """轻量悬停提示：鼠标停 500ms 在控件上时显示一行说明。

    表单空间紧张，字段说明放这里比每行加一行小字更省高度。
    """

    def __init__(self, widget: tk.Misc, text: str, delay: int = 500):
        self.widget = widget
        self.text = text
        self.delay = delay
        self._job: Optional[str] = None
        self._window: Optional[tk.Toplevel] = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        try:
            self._job = self.widget.after(self.delay, self._show)
        except Exception:
            self._job = None

    def _cancel(self) -> None:
        if self._job is not None:
            try:
                self.widget.after_cancel(self._job)
            except Exception:
                pass
            self._job = None

    def _show(self) -> None:
        if self._window is not None or not self.text:
            return
        try:
            window = tk.Toplevel(self.widget)
            window.wm_overrideredirect(True)
            window.configure(bg="#3A404C")
            label = tk.Label(
                window,
                text=self.text,
                bg="#3A404C",
                fg="#FFFFFF",
                font=("Microsoft YaHei UI", 9),
                padx=8,
                pady=4,
                justify="left",
            )
            label.pack()
            x = self.widget.winfo_rootx() + 12
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
            window.geometry(f"+{x}+{y}")
            self._window = window
        except Exception:
            self._window = None

    def _hide(self, _event=None) -> None:
        self._cancel()
        if self._window is not None:
            try:
                self._window.destroy()
            except Exception:
                pass
            self._window = None


# --------------------------------------------------------------------------- #
# 名单表格
# --------------------------------------------------------------------------- #
_COLS = ("seq", "college", "major_class", "name", "sid")
_TITLES = {"seq": "序号", "college": "学院", "major_class": "专业班级", "name": "姓名", "sid": "学号"}
_WIDTHS = {"seq": 58, "college": 118, "major_class": 146, "name": 86, "sid": 124}
_EDITABLE = ("college", "major_class", "name", "sid")


class PeopleTable(ttk.Frame):
    """一个分组的人员表格：可双击修改单元格、增删行、上下移动、粘贴名单。

    行数据只保存四个字符串（学院/专业班级/姓名/学号），空行允许存在，
    真正往引擎里送的时候由调用方过滤空行。
    """

    def __init__(
        self,
        master: tk.Misc,
        *,
        on_change: Optional[Callable[[], None]] = None,
        hint: str = "",
    ):
        super().__init__(master)
        self.on_change = on_change
        self._rows: List[List[str]] = []
        self._editor: Optional[ttk.Entry] = None
        self._edit_pos: Optional[tuple[int, str]] = None

        self.tree = ttk.Treeview(self, columns=_COLS, show="headings", selectmode="extended", height=8)
        for col in _COLS:
            self.tree.heading(col, text=_TITLES[col])
            self.tree.column(
                col,
                width=_WIDTHS[col],
                minwidth=_WIDTHS[col] // 2,
                anchor="center" if col in ("seq", "name", "sid") else "w",
                stretch=col in ("college", "major_class"),
            )
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        self.hsb = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=self.vsb.set, xscrollcommand=self.hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")
        self.hsb.grid(row=1, column=0, sticky="ew")

        bar = ttk.Frame(self)
        bar.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        self._mk(bar, "＋ 增行", self.add_row).pack(side="left")
        self._mk(bar, "－ 删行", self.remove_selected).pack(side="left", padx=(6, 0))
        self._mk(bar, "↑ 上移", lambda: self.move(-1)).pack(side="left", padx=(6, 0))
        self._mk(bar, "↓ 下移", lambda: self.move(1)).pack(side="left", padx=(6, 0))
        self._mk(bar, "清空", self.clear).pack(side="left", padx=(6, 0))
        self._mk(bar, "粘贴", self.paste_from_clipboard).pack(side="right")
        if hint:
            ttk.Label(bar, text=hint, style="Hint.TLabel").pack(side="right", padx=(0, 10))

        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)

        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Return>", self._on_return)
        self.tree.bind("<Control-v>", self._on_paste_key)
        self.tree.bind("<Control-V>", self._on_paste_key)
        self.tree.bind("<Delete>", lambda _e: self.remove_selected())
        self.tree.bind("<MouseWheel>", lambda _e: self._cancel_edit(), add="+")
        self.tree.bind("<Configure>", lambda _e: self._cancel_edit(), add="+")
        self.tree.bind("<Configure>", lambda _e: self.after_idle(self._sync_scrollbars), add="+")

    # -- 对外接口 -- #
    def get_rows(self) -> List[List[str]]:
        """返回所有非空行（去掉首尾空白，保留空单元格）。"""
        rows = []
        for row in self._rows:
            cells = [str(c).strip() for c in row[:4]]
            cells += [""] * (4 - len(cells))
            if any(cells):
                rows.append(cells)
        return rows

    def set_rows(self, rows: Iterable[Sequence[str]]) -> None:
        self._rows = [[str(c or "").strip() for c in list(r)[:4]] for r in rows]
        self._refresh()
        self._notify()

    def count(self) -> int:
        return len(self.get_rows())

    def add_row(self) -> int:
        index = len(self._rows)
        selected = self.tree.selection()
        if selected:
            index = int(selected[-1]) + 1
        self._rows.insert(index, ["", "", "", ""])
        self._refresh()
        self._select(index)
        self._notify()
        return index

    def remove_selected(self) -> None:
        selected = sorted((int(i) for i in self.tree.selection()), reverse=True)
        if not selected:
            return
        for index in selected:
            if 0 <= index < len(self._rows):
                self._rows.pop(index)
        self._refresh()
        self._notify()

    def move(self, delta: int) -> None:
        selected = [int(i) for i in self.tree.selection()]
        if len(selected) != 1:
            return
        index = selected[0]
        target = index + delta
        if not (0 <= index < len(self._rows) and 0 <= target < len(self._rows)):
            return
        self._rows[index], self._rows[target] = self._rows[target], self._rows[index]
        self._refresh()
        self._select(target)
        self._notify()

    def clear(self) -> None:
        if not self._rows:
            return
        self._rows.clear()
        self._refresh()
        self._notify()

    def paste_from_clipboard(self) -> int:
        """读剪贴板并插入名单，返回插入条数。"""
        text = paste.read_clipboard(self)
        return self.paste_text(text)

    def paste_text(self, text: str) -> int:
        rows = paste.parse_rows(text)
        if not rows:
            return 0
        # 先把末尾的空行填掉，避免粘贴后表格里留一堆空行
        filled = 0
        while filled < len(rows):
            empty_index = next(
                (i for i, r in enumerate(self._rows) if not any(c.strip() for c in r)), None
            )
            if empty_index is None:
                break
            self._rows[empty_index] = rows[filled]
            filled += 1
        for row in rows[filled:]:
            self._rows.append(list(row))
        self._refresh()
        self._notify()
        return len(rows)

    # -- 内部：刷新与选中 -- #
    def _refresh(self) -> None:
        self._cancel_edit()
        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        for index, row in enumerate(self._rows):
            values = [str(index + 1)] + [str(c) for c in row[:4]]
            values += [""] * (5 - len(values))
            self.tree.insert("", "end", iid=str(index), values=values)
        want = [iid for iid in selected if iid in self.tree.get_children()]
        if want:
            self.tree.selection_set(want)
        self.after_idle(self._sync_scrollbars)

    def _sync_scrollbars(self) -> None:
        """列宽/行数放得下时就隐藏对应滚动条（窄窗口仍能滚动查看）。"""
        try:
            tree = self.tree
            total_width = sum(int(tree.column(col, "width")) for col in _COLS)
            need_h = total_width > tree.winfo_width() + 2
            rowheight = 24
            try:
                rowheight = int(ttk.Style(self).lookup("Treeview", "rowheight") or 24)
            except Exception:
                pass
            need_v = len(self._rows) * rowheight > tree.winfo_height() + 2
            if need_h:
                self.hsb.grid(row=1, column=0, sticky="ew")
            else:
                self.hsb.grid_remove()
            if need_v:
                self.vsb.grid(row=0, column=1, sticky="ns")
            else:
                self.vsb.grid_remove()
        except Exception:
            pass

    def _select(self, index: int) -> None:
        iid = str(index)
        if iid in self.tree.get_children():
            self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.tree.see(iid)

    def _notify(self) -> None:
        if self.on_change:
            try:
                self.on_change()
            except Exception:
                pass

    def _mk(self, parent: tk.Misc, text: str, command) -> ttk.Button:
        return ttk.Button(parent, text=text, style="Small.TButton", command=command)

    # -- 内部：单元格编辑 -- #
    def _on_double_click(self, event) -> None:
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        row_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not row_id or not col_id:
            return
        try:
            col_index = int(col_id.replace("#", "")) - 1
        except ValueError:
            return
        column = _COLS[col_index]
        if column not in _EDITABLE:
            return
        self._begin_edit(int(row_id), column)

    def _on_return(self, _event=None) -> None:
        selected = self.tree.selection()
        if not selected:
            if not self._rows:
                self.add_row()
            if self._rows:
                self._select(0)
                self._begin_edit(0, "college")
            return
        self._begin_edit(int(selected[0]), "college")

    def _on_editor_tab(self, _event=None) -> str:
        self._commit_edit(move_next=True)
        return "break"

    def _begin_edit(self, row_index: int, column: str) -> None:
        if not (0 <= row_index < len(self._rows)):
            return
        self._cancel_edit()
        iid = str(row_index)
        try:
            bbox = self.tree.bbox(iid, column)
        except Exception:
            bbox = ""
        if not bbox:
            self.tree.see(iid)
            self.update_idletasks()
            try:
                bbox = self.tree.bbox(iid, column)
            except Exception:
                bbox = ""
        if not bbox:
            return
        x, y, width, height = bbox
        cell_index = list(_COLS).index(column) - 1
        entry = ttk.Entry(self.tree)
        entry.insert(0, self._rows[row_index][cell_index] if cell_index < len(self._rows[row_index]) else "")
        entry.select_range(0, "end")
        entry.place(x=x, y=y, width=width, height=height)
        entry.focus_set()
        entry.bind("<Return>", lambda _e: self._commit_edit(move_next=True))
        entry.bind("<Tab>", self._on_editor_tab)
        entry.bind("<Escape>", lambda _e: self._cancel_edit())
        entry.bind("<FocusOut>", lambda _e: self._commit_edit())
        self._editor = entry
        self._edit_pos = (row_index, column)
        self.tree.selection_set(iid)

    def _commit_edit(self, move_next: bool = False) -> None:
        if self._editor is None or self._edit_pos is None:
            return
        entry = self._editor
        row_index, column = self._edit_pos
        value = entry.get().strip()
        self._editor = None
        self._edit_pos = None
        try:
            entry.destroy()
        except Exception:
            pass
        cell_index = list(_COLS).index(column) - 1
        if 0 <= row_index < len(self._rows) and 0 <= cell_index < 4:
            row = self._rows[row_index]
            while len(row) < 4:
                row.append("")
            row[cell_index] = value
        self._refresh()

        if move_next and 0 <= row_index < len(self._rows):
            # 回车后跳到下一行的同一列，方便连续录入
            next_index = row_index + 1
            if next_index >= len(self._rows):
                self._rows.append(["", "", "", ""])
            self._refresh()
            self._select(next_index)
            self._begin_edit(next_index, column)
        elif 0 <= row_index < len(self._rows):
            self._select(row_index)
        self._notify()

    def _cancel_edit(self) -> None:
        if self._editor is None:
            return
        entry, self._editor, self._edit_pos = self._editor, None, None
        try:
            entry.destroy()
        except Exception:
            pass

    def _on_paste_key(self, _event=None) -> str:
        self.paste_from_clipboard()
        return "break"
