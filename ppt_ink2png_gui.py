# -*- coding: utf-8 -*-
"""PPT 笔迹转 PNG —— 图形界面（CustomTkinter 版，支持批量与浅色/深色外观）

双击 exe 即可使用；核心转换逻辑在 ppt_ink2png.py 里。
（命令行请用：python ppt_ink2png.py --help，主要方便开发与测试）
"""
import ctypes
import json
import os
import queue
import shutil
import sys
import threading
import traceback
from pathlib import Path

# 先开 DPI 感知，再把 Tk 拉起来：高分屏下文字才清晰锐利（不糊）
if sys.platform == "win32":
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

import ppt_ink2png as core

APP_TITLE = "PPT 笔迹转 PNG"
VERSION = core.__version__
FONT = "Microsoft YaHei UI"
MONO = "Consolas"
SYMBOL = "Segoe UI Symbol"

# ---------------- 配色（浅色 / 深色两套） ----------------
PALETTES = {
    "light": {
        "BG": "#F3F5FA", "CARD": "#FFFFFF", "CARD_BORDER": "#E3E8F3",
        "TEXT": "#1B2030", "MUTED": "#7B8398",
        "SOFT": "#EEF1F8", "SOFT_HOVER": "#E2E7F4",
        "ACCENT": "#4C6BEF", "ACCENT_HOVER": "#3B58D9", "ACCENT_SOFT": "#E6EBFF",
        "SUCCESS": "#17A673", "WARN": "#D98E04", "DANGER": "#DC4C4C",
        "LOG_BG": "#141824", "LOG_FG": "#D8DDEC",
        "ENTRY_BG": "#FAFBFE", "PLACEHOLDER": "#A0A7B8",
        "HEAD_BG": "#F1F4FA", "HEAD_HOVER": "#E8ECF6",
        "CHECK_BORDER": "#B8C0D6", "PROG_BG": "#E1E6F3",
        "DANGER_BG": "#FDECEC", "DANGER_BG_HOVER": "#FAD9D9",
        "SEG_SEL": "#D5DFFF", "SEG_SEL_HOVER": "#C7D4FF",
        "BTN_TEXT": "#FFFFFF",
        "SCROLL_BTN": "#D8DEEB", "SCROLL_BTN_HOVER": "#C4CDDF",
        "TREE_SEL": "#E6EBFF",
    },
    "dark": {
        "BG": "#181C26", "CARD": "#222838", "CARD_BORDER": "#303850",
        "TEXT": "#EEF1F8", "MUTED": "#8E97B0",
        "SOFT": "#2B3245", "SOFT_HOVER": "#364057",
        "ACCENT": "#5B79FF", "ACCENT_HOVER": "#7089FF", "ACCENT_SOFT": "#26325C",
        "SUCCESS": "#3DD68C", "WARN": "#F2B441", "DANGER": "#FF6B6B",
        "LOG_BG": "#0F131C", "LOG_FG": "#D8DDEC",
        "ENTRY_BG": "#1B202D", "PLACEHOLDER": "#6C7690",
        "HEAD_BG": "#2A3145", "HEAD_HOVER": "#343C55",
        "CHECK_BORDER": "#4A5470", "PROG_BG": "#2C3346",
        "DANGER_BG": "#3A262B", "DANGER_BG_HOVER": "#4A2F35",
        "SEG_SEL": "#34447A", "SEG_SEL_HOVER": "#3F5190",
        "BTN_TEXT": "#FFFFFF",
        "SCROLL_BTN": "#39415A", "SCROLL_BTN_HOVER": "#465072",
        "TREE_SEL": "#2C3A66",
    },
}

APPEARANCE_ORDER = ["system", "light", "dark"]
APPEARANCE_NAME = {"system": "跟随系统", "light": "浅色", "dark": "深色"}
APPEARANCE_ICON = {"system": "◐", "light": "☀", "dark": "☾"}
ICON_MODE = {v: k for k, v in APPEARANCE_ICON.items()}

MODE_LABELS = {
    "笔迹 PNG + 替换 PPT": "both",
    "只要笔迹 PNG": "extract",
    "只要替换 PPT": "replace",
    "整页 PNG": "slide",
}

DPI_CHOICES = {
    "150 dpi · 草稿": 150,
    "240 dpi · 普通": 240,
    "300 dpi · 高清": 300,
    "400 dpi · 默认": 400,
    "600 dpi · 印刷级": 600,
}

# 状态 → 配色角色
STATUS_COLOR = {
    "完成": "SUCCESS",
    "无笔迹(已复制)": "WARN",
    "没有笔迹": "WARN",
    "已跳过": "MUTED",
    "失败": "DANGER",
    "已取消": "MUTED",
    "转换中": "ACCENT",
    "等待": "MUTED",
}

def _system_is_dark():
    """读取 Windows 当前是否处于深色模式（跟随系统用，避免依赖额外的库）"""
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as k:
                val, _ = winreg.QueryValueEx(k, "AppsUseLightTheme")
                return int(val) == 0
        except Exception:
            return False
    return False


def _enable_dpi_again():
    """customtkinter 初始化前后都保证 DPI 感知"""
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            pass


def _settings_path():
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "ppt-ink2png" / "settings.json"


def _load_settings():
    try:
        with open(_settings_path(), "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return {}


def _save_settings(data):
    try:
        p = _settings_path()
        p.parent.mkdir(parents=True, exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


class QueueWriter:
    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(("log", s))

    def flush(self):
        pass


class App:
    def __init__(self, root):
        self.root = root
        self.files = []          # [Path, ...]
        self.meta = {}           # path -> "6 页 · 笔迹 6 页"
        self.status = []         # 与 files 对齐
        self.queue = queue.Queue()
        self.worker = None
        self.cancel_flag = False
        self.running = False
        self.last_out = None
        self._pump_job = None
        self._theme = []         # [(widget, {kwarg: palette_key})]
        self._settings = _load_settings()

        self.appearance = self._settings.get("appearance", "system")
        if self.appearance not in APPEARANCE_ORDER:
            self.appearance = "system"
        ctk.set_appearance_mode(self.appearance)   # 只在启动时设一次，避免切换时 CTk 全量重绘
        self._resolved = self._resolve()
        self.pal = PALETTES.get(self._resolved, PALETTES["light"])
        self._theme_tick = 0

        root.title(APP_TITLE)
        root.geometry("1100x820")
        root.minsize(960, 720)
        self.ui_scale = max(1.0, float(root.winfo_fpixels("1i")) / 96.0)
        root.configure(fg_color=self.pal["BG"])
        base = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
        for cand in (base / "assets" / "icon.ico", base / "icon.ico"):
            if cand.exists():
                try:
                    root.iconbitmap(str(cand))
                except Exception:
                    pass
                break

        self.f_title = ctk.CTkFont(family=FONT, size=20, weight="bold")
        self.f_sub = ctk.CTkFont(family=FONT, size=11)
        self.f_h = ctk.CTkFont(family=FONT, size=13, weight="bold")
        self.f_body = ctk.CTkFont(family=FONT, size=12)
        self.f_small = ctk.CTkFont(family=FONT, size=11)
        self.f_btn = ctk.CTkFont(family=FONT, size=12, weight="bold")
        self.f_mono = ctk.CTkFont(family=MONO, size=12)
        self.f_icon = ctk.CTkFont(family=SYMBOL, size=16)

        self._build_header()
        self._build_footer()
        self._build_body()
        self._init_ttk()
        self._setup_tree_style()

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._pump_job = root.after(80, self.pump)
        self.refresh_tree()
        self._place_window()

    # ================= 主题 =================
    def _reg(self, widget, **mapping):
        """登记需要跟随主题变色的控件：mapping 的值若是配色角色则动态解析"""
        self._theme.append((widget, mapping))
        self._apply_colors(widget, mapping)
        return widget

    def _apply_colors(self, widget, mapping):
        try:
            widget.configure(**{k: self.pal.get(v, v) for k, v in mapping.items()})
        except Exception:
            pass

    def _resolve(self):
        if self.appearance == "dark":
            return "dark"
        if self.appearance == "light":
            return "light"
        return "dark" if _system_is_dark() else "light"

    def _apply_palette(self):
        """按当前解析出的明暗主题，刷新所有控件颜色（不重建列表、不触发 CTk 全量重绘）"""
        self.pal = PALETTES.get(self._resolved, PALETTES["light"])
        P = self.pal
        for w, m in self._theme:
            self._apply_colors(w, m)
        self.root.configure(fg_color=P["BG"])
        try:
            self.wrap.configure(bg=P["CARD"])
        except Exception:
            pass
        self._setup_tree_style()
        for name, role in STATUS_COLOR.items():
            self.tree.tag_configure(name, foreground=P.get(role, role))
        self._update_theme_btn()
        self._set_titlebar_dark(self._resolved == "dark")

    def _set_titlebar_dark(self, dark):
        """Windows 11 深色标题栏（失败不影响使用）"""
        if sys.platform != "win32":
            return
        try:
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id())
            val = ctypes.c_int(1 if dark else 0)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(val),
                                                       ctypes.sizeof(val))
        except Exception:
            pass

    def _update_theme_btn(self):
        try:
            icon = APPEARANCE_ICON.get(self.appearance, "◐")
            if self.theme_seg.get() != icon:
                self.theme_seg.set(icon)
        except Exception:
            pass

    def _on_theme_seg(self, value):
        mode = ICON_MODE.get(value)
        if mode:
            self.set_appearance(mode)

    def set_appearance(self, mode, save=True):
        mode = {"auto": "system", "浅色": "light", "深色": "dark"}.get(mode, mode)
        if mode not in APPEARANCE_ORDER:
            return False
        self.appearance = mode
        self._resolved = self._resolve()
        self._apply_palette()
        if save:
            self._settings["appearance"] = mode
            _save_settings(self._settings)
        return True

    def _place_window(self):
        """把窗口挪到屏幕内并居中（按真实像素算，避免 CTk 缩放后跑出屏幕）"""
        root = self.root
        root.update()
        w, h = root.winfo_width(), root.winfo_height()
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        left, top = 0, 0
        try:
            import ctypes
            from ctypes import wintypes
            rc = wintypes.RECT()
            if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rc), 0):
                left, top, sw, sh = rc.left, rc.top, rc.right - rc.left, rc.bottom - rc.top
        except Exception:
            pass
        x = left + max(0, (sw - w) // 2)
        y = top + max(0, (sh - h) // 2 - 40)
        tk.Tk.geometry(root, "%dx%d+%d+%d" % (w, h, x, y))
        self._set_titlebar_dark(self._resolved == "dark")

    # ================= 界面搭建 =================
    def _build_header(self):
        head = ctk.CTkFrame(self.root, fg_color="transparent")
        head.pack(fill="x", padx=22, pady=(12, 6))

        left = ctk.CTkFrame(head, fg_color="transparent")
        left.pack(side="left")
        title_row = ctk.CTkFrame(left, fg_color="transparent")
        title_row.pack(anchor="w")
        t = ctk.CTkLabel(title_row, text="PPT 笔迹转 PNG", font=self.f_title)
        self._reg(t, text_color="TEXT").pack(side="left")

        badge = ctk.CTkLabel(title_row, text=" v%s " % VERSION, font=self.f_small,
                             corner_radius=8, height=22)
        self._reg(badge, text_color="ACCENT", fg_color="ACCENT_SOFT")
        badge.pack(side="left", padx=(8, 0), pady=(4, 0))

        sub = ctk.CTkLabel(left, text="把手写批注抠成透明底 PNG，并把笔迹替换成图片，效果与原稿一致",
                           font=self.f_sub)
        self._reg(sub, text_color="MUTED").pack(anchor="w", pady=(2, 0))

        about = ctk.CTkButton(head, text="关于", width=64, height=30, corner_radius=8,
                              font=self.f_small, command=self.show_about)
        self._reg(about, fg_color="SOFT", hover_color="SOFT_HOVER", text_color="TEXT")
        about.pack(side="right")

        self.theme_seg = ctk.CTkSegmentedButton(
            head, values=[APPEARANCE_ICON[m] for m in APPEARANCE_ORDER],
            width=102, height=30, corner_radius=15, font=self.f_icon,
            command=self._on_theme_seg)
        self._reg(self.theme_seg, fg_color="SOFT", selected_color="SEG_SEL",
                  selected_hover_color="SEG_SEL_HOVER", unselected_color="SOFT",
                  unselected_hover_color="SOFT_HOVER", text_color="TEXT")
        self.theme_seg.set(APPEARANCE_ICON.get(self.appearance, "◐"))
        self.theme_seg.pack(side="right", padx=(0, 8))

    def _card(self, parent, title=None, expand=False):
        card = ctk.CTkFrame(parent, corner_radius=14, border_width=1)
        self._reg(card, fg_color="CARD", border_color="CARD_BORDER")
        card.pack(fill="both" if expand else "x", expand=expand, padx=22, pady=(0, 12))
        if title:
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=16, pady=(9, 2))
            lb = ctk.CTkLabel(row, text=title, font=self.f_h)
            self._reg(lb, text_color="TEXT").pack(side="left")
        return card

    def _sec_btn(self, parent, text, command, width=96):
        btn = ctk.CTkButton(parent, text=text, width=width, height=32, corner_radius=9,
                            font=self.f_body, command=command)
        self._reg(btn, fg_color="SOFT", hover_color="SOFT_HOVER", text_color="TEXT")
        return btn

    def _body_label(self, parent, text, width=0, **pack_kw):
        lb = ctk.CTkLabel(parent, text=text, font=self.f_body, anchor="w", width=width)
        self._reg(lb, text_color="TEXT")
        lb.pack(**pack_kw)
        return lb

    def _build_body(self):
        body = ctk.CTkFrame(self.root, fg_color="transparent")
        body.pack(fill="both", expand=True)

        # ---------- 文件列表 ----------
        card = self._card(body, "文件列表", expand=True)

        bar = ctk.CTkFrame(card, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=(0, 6))
        add_btn = ctk.CTkButton(bar, text="＋ 添加文件", width=108, height=32, corner_radius=9,
                                font=self.f_btn, command=self.add_files)
        self._reg(add_btn, fg_color="ACCENT", hover_color="ACCENT_HOVER", text_color="BTN_TEXT")
        add_btn.pack(side="left")
        self._sec_btn(bar, "添加文件夹", self.add_folder, 104).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "移除选中", self.remove_selected, 92).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "清空", self.clear_all, 68).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "检查笔迹", self.check_list, 92).pack(side="left", padx=(8, 0))
        self.count_label = ctk.CTkLabel(bar, text="还没有添加文件", font=self.f_small)
        self._reg(self.count_label, text_color="MUTED")
        self.count_label.pack(side="right")

        self.wrap = tk.Frame(card, bg=self.pal["CARD"], highlightthickness=0)
        self.wrap.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        sc = self.ui_scale
        cols = ("name", "meta", "status")
        self.tree = ttk.Treeview(self.wrap, columns=cols, show="headings", selectmode="extended",
                                 style="Ink.Treeview", height=4)
        self.tree.heading("name", text="文件", anchor="w")
        self.tree.heading("meta", text="笔迹", anchor="w")
        self.tree.heading("status", text="状态", anchor="w")
        self.tree.column("name", width=int(600 * sc), minwidth=int(300 * sc), anchor="w")
        self.tree.column("meta", width=int(170 * sc), minwidth=int(140 * sc), anchor="w", stretch=False)
        self.tree.column("status", width=int(120 * sc), minwidth=int(100 * sc), anchor="w", stretch=False)
        sb = ttk.Scrollbar(self.wrap, orient="vertical", command=self.tree.yview,
                           style="Ink.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Delete>", lambda e: self.remove_selected())

        self.empty_label = ctk.CTkLabel(
            self.wrap, text="把 pptx 文件或整个文件夹添加进来\n支持批量，一次转换几十上百份课件",
            font=self.f_sub, justify="center")
        self._reg(self.empty_label, text_color="MUTED")

        # ---------- 转换设置 ----------
        card2 = self._card(body, "转换设置")
        r1 = ctk.CTkFrame(card2, fg_color="transparent")
        r1.pack(fill="x", padx=16, pady=(0, 6))
        self._body_label(r1, "输出内容", width=64, side="left")
        self.mode_seg = ctk.CTkSegmentedButton(
            r1, values=list(MODE_LABELS.keys()), height=32, corner_radius=9,
            font=self.f_body, command=self._on_mode_change)
        self._reg(self.mode_seg, fg_color="SOFT", selected_color="SEG_SEL",
                  selected_hover_color="SEG_SEL_HOVER", unselected_color="SOFT",
                  unselected_hover_color="SOFT_HOVER", text_color="TEXT")
        self.mode_seg.set("笔迹 PNG + 替换 PPT")
        self.mode_seg.pack(side="left")

        self._body_label(r1, "清晰度", width=56, side="left", padx=(18, 0))
        self.dpi_menu = ctk.CTkOptionMenu(
            r1, values=list(DPI_CHOICES.keys()), width=148, height=32, corner_radius=9,
            font=self.f_body, dropdown_font=self.f_body)
        self._reg(self.dpi_menu, fg_color="SOFT", button_color="SOFT",
                  button_hover_color="SOFT_HOVER", text_color="TEXT",
                  dropdown_fg_color="CARD", dropdown_hover_color="SOFT",
                  dropdown_text_color="TEXT")
        self.dpi_menu.set("400 dpi · 默认")
        self.dpi_menu.pack(side="left")

        r2 = ctk.CTkFrame(card2, fg_color="transparent")
        r2.pack(fill="x", padx=16, pady=(0, 6))
        self._body_label(r2, "输出位置", width=64, side="left")
        self.out_entry = ctk.CTkEntry(
            r2, height=32, corner_radius=9, font=self.f_body, border_width=1,
            placeholder_text="留空 = 在每个 PPT 旁边生成输出文件夹")
        self._reg(self.out_entry, fg_color="ENTRY_BG", border_color="CARD_BORDER",
                  text_color="TEXT", placeholder_text_color="PLACEHOLDER")
        self.out_entry.pack(side="left", fill="x", expand=True)
        self._sec_btn(r2, "浏览…", self.pick_out, 64).pack(side="left", padx=(8, 0))

        r3 = ctk.CTkFrame(card2, fg_color="transparent")
        r3.pack(fill="x", padx=16, pady=(0, 9))
        self.recursive_var = tk.BooleanVar(value=False)
        self.skip_var = tk.BooleanVar(value=True)
        for text, var, pad in (("文件夹含子文件夹", self.recursive_var, (0, 0)),
                               ("跳过已经转换过的文件", self.skip_var, (18, 0))):
            cb = ctk.CTkCheckBox(r3, text=text, variable=var, font=self.f_body,
                                 checkbox_width=18, checkbox_height=18, corner_radius=5,
                                 border_width=2)
            self._reg(cb, text_color="TEXT", fg_color="ACCENT", hover_color="ACCENT_HOVER",
                      border_color="CHECK_BORDER", checkmark_color="BTN_TEXT")
            cb.pack(side="left", padx=pad)

    def _build_footer(self):
        foot = ctk.CTkFrame(self.root, fg_color="transparent")
        foot.pack(side="bottom", fill="x", padx=22, pady=(0, 12))

        prow = ctk.CTkFrame(foot, fg_color="transparent")
        prow.pack(fill="x", pady=(0, 8))
        self.prog = ctk.CTkProgressBar(prow, height=8, corner_radius=4)
        self._reg(self.prog, fg_color="PROG_BG", progress_color="ACCENT")
        self.prog.set(0)
        self.prog.pack(side="left", fill="x", expand=True)
        self.status_label = ctk.CTkLabel(prow, text="就绪", font=self.f_small,
                                         width=180, anchor="e")
        self._reg(self.status_label, text_color="MUTED")
        self.status_label.pack(side="left", padx=(12, 10))
        self.open_btn = self._sec_btn(prow, "打开输出目录", self.open_output, 104)
        self.open_btn.configure(state="disabled")
        self.open_btn.pack(side="left", padx=(0, 8))
        self.stop_btn = ctk.CTkButton(prow, text="停止", width=64, height=34, corner_radius=9,
                                      font=self.f_btn, command=self.stop, state="disabled")
        self._reg(self.stop_btn, fg_color="DANGER_BG", hover_color="DANGER_BG_HOVER",
                  text_color="DANGER")
        self.stop_btn.pack(side="left", padx=(0, 8))
        self.start_btn = ctk.CTkButton(prow, text="开始转换", width=112, height=34, corner_radius=9,
                                       font=self.f_btn, command=self.start)
        self._reg(self.start_btn, fg_color="ACCENT", hover_color="ACCENT_HOVER",
                  text_color="BTN_TEXT")
        self.start_btn.pack(side="left")

        self.log = ctk.CTkTextbox(foot, height=90, corner_radius=12, font=self.f_mono, wrap="word",
                                  border_width=0, activate_scrollbars=True)
        self._reg(self.log, fg_color="LOG_BG", text_color="LOG_FG",
                  scrollbar_button_color="SCROLL_BTN", scrollbar_button_hover_color="SCROLL_BTN_HOVER")
        self.log.pack(fill="both", expand=True)
        self.log.configure(state="disabled")

    def _init_ttk(self):
        """ttk 主题只设置一次，切换深浅色时只改颜色不重设主题（避免卡顿）"""
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass

    def _setup_tree_style(self):
        P = self.pal
        st = ttk.Style()
        sc = self.ui_scale
        st.configure("Ink.Treeview", background=P["CARD"], fieldbackground=P["CARD"],
                     foreground=P["TEXT"], borderwidth=0, relief="flat",
                     rowheight=int(32 * sc), font=(FONT, -int(13 * sc)))
        st.configure("Ink.Treeview.Heading", background=P["HEAD_BG"], foreground=P["MUTED"],
                     borderwidth=0, relief="flat", font=(FONT, -int(12 * sc), "bold"),
                     padding=(int(6 * sc), int(6 * sc)))
        st.map("Ink.Treeview.Heading", background=[("active", P["HEAD_HOVER"])])
        st.map("Ink.Treeview", background=[("selected", P["TREE_SEL"])],
               foreground=[("selected", P["TEXT"])])
        st.layout("Ink.Treeview", [("Ink.Treeview.treearea", {"sticky": "nswe"})])
        st.configure("Ink.Vertical.TScrollbar", troughcolor=P["CARD"], background=P["SOFT_HOVER"],
                     bordercolor=P["CARD"], arrowcolor=P["MUTED"],
                     darkcolor=P["CARD"], lightcolor=P["CARD"], gripcount=0, relief="flat")
        st.map("Ink.Vertical.TScrollbar", background=[("active", P["MUTED"])])

    # ================= 文件管理 =================
    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.files):
            st = self.status[i] if i < len(self.status) else "等待"
            meta = self.meta.get(str(p), "—")
            self.tree.insert("", "end", iid=str(i), values=(str(p), meta, st),
                             tags=(st,))
        for name, role in STATUS_COLOR.items():
            self.tree.tag_configure(name, foreground=self.pal.get(role, role))
        n = len(self.files)
        self.count_label.configure(text=("共 %d 个文件" % n) if n else "还没有添加文件")
        if n == 0:
            self.empty_label.place(relx=0.5, rely=0.56, anchor="center")
        else:
            self.empty_label.place_forget()

    def _inspect(self, p):
        try:
            info = core.inspect_deck(p)
            pages = info["ink_pages"]
            if pages:
                return "%d 页 · 笔迹 %d 页" % (info["slides"], len(pages))
            return "%d 页 · 无笔迹" % info["slides"]
        except Exception as exc:
            return "读取失败：%s" % str(exc)[:20]

    def add_paths(self, paths, recursive=False, quiet=False):
        picked = core.gather_targets([str(p) for p in paths], recursive)
        have = {str(p).lower() for p in self.files}
        add = 0
        for q in picked:
            if str(q).lower() in have:
                continue
            self.files.append(q)
            self.status.append("等待")
            self.meta[str(q)] = self._inspect(q)
            have.add(str(q).lower())
            add += 1
        self.refresh_tree()
        if add:
            self.write_log("已添加 %d 个文件（共 %d 个）\n" % (add, len(self.files)))
        elif not quiet:
            self.write_log("没有新的 pptx 可以添加。\n")

    def add_files(self):
        names = filedialog.askopenfilenames(
            title="选择 PPT 文件",
            filetypes=[("PowerPoint 演示文稿", "*.pptx *.pptm"), ("所有文件", "*.*")])
        if names:
            self.add_paths(names)

    def add_folder(self):
        d = filedialog.askdirectory(title="选择包含 PPT 的文件夹")
        if d:
            self.add_paths([d], self.recursive_var.get())

    def remove_selected(self):
        sel = set(int(i) for i in self.tree.selection())
        if not sel:
            return
        self.files = [p for i, p in enumerate(self.files) if i not in sel]
        self.status = [s for i, s in enumerate(self.status) if i not in sel]
        self.refresh_tree()

    def clear_all(self):
        if self.worker and self.worker.is_alive():
            self.write_log("正在转换中，先停止再清空。\n")
            return
        self.files, self.status = [], []
        self.refresh_tree()

    def check_list(self):
        for i, p in enumerate(self.files):
            self.meta[str(p)] = self._inspect(p)
        self.refresh_tree()

    def pick_out(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.out_entry.delete(0, "end")
            self.out_entry.insert(0, d)

    def open_output(self):
        if self.last_out and Path(self.last_out).exists():
            os.startfile(str(self.last_out))
        else:
            self.write_log("还没有输出目录可打开。\n")

    def show_about(self):
        messagebox.showinfo(
            APP_TITLE,
            "PPT 笔迹转 PNG v%s\n\n"
            "把 PPT 里的手写笔迹（墨迹 / 自由曲线）抽成透明底 PNG，\n"
            "并可生成笔迹已替换为 PNG 的新 PPT，观感与原稿一致。\n\n"
            "许可协议：MIT + No Capture License (MITNC-1.1)\nSource-Available · SPDX: LicenseRef-MITNC-1.1" % VERSION)

    # ================= 选项读取 =================
    def current_mode(self):
        return MODE_LABELS.get(self.mode_seg.get(), "both")

    def _on_mode_change(self, _value=None):
        pass

    def current_dpi(self):
        return DPI_CHOICES.get(self.dpi_menu.get(), 400)

    # ================= 日志与转换流程 =================
    def write_log(self, s):
        self.log.configure(state="normal")
        self.log.insert("end", s)
        self.log.see("end")
        self.log.configure(state="disabled")

    def pump(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self.write_log(payload)
                elif kind == "status":
                    idx, st = payload
                    if idx < len(self.status):
                        self.status[idx] = st
                        if self.tree.exists(str(idx)):
                            p = self.files[idx]
                            self.tree.item(str(idx), values=(str(p), self.meta.get(str(p), "—"), st),
                                           tags=(st,))
                elif kind == "progress":
                    cur, total, label = payload
                    self.prog.set(cur / total if total else 1)
                    self.status_label.configure(text=label)
                elif kind == "done":
                    self.finish(payload)
        except queue.Empty:
            pass
        # “跟随系统”时，系统切换深浅色后自动跟随（约每 0.4 秒查一次）
        self._theme_tick += 1
        if self.appearance == "system" and self._theme_tick % 5 == 0:
            try:
                resolved = self._resolve()
                if resolved != self._resolved:
                    self._resolved = resolved
                    self._apply_palette()
            except Exception:
                pass
        self._pump_job = self.root.after(80, self.pump)

    def start(self):
        if self.running or (self.worker and self.worker.is_alive()):
            return
        if not self.files:
            messagebox.showinfo(APP_TITLE, "先添加要转换的 PPT 文件或文件夹。")
            return
        self.running = True

        dpi = self.current_dpi()
        mode = self.current_mode()
        out_root = self.out_entry.get().strip() or None
        skip = self.skip_var.get()
        files = list(self.files)

        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.prog.set(0)
        self.status_label.configure(text="准备中…")
        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.cancel_flag = False
        for i in range(len(self.files)):
            self.status[i] = "等待"
        self.refresh_tree()

        self.worker = threading.Thread(
            target=self.run_batch, args=(files, dpi, mode, out_root, skip), daemon=True)
        self.worker.start()

    def stop(self):
        if self.worker and self.worker.is_alive():
            self.cancel_flag = True
            self.write_log("\n正在停止（当前文件完成后终止）…\n")
            self.stop_btn.configure(state="disabled")

    def run_batch(self, files, dpi, mode, out_root, skip):
        q = self.queue
        writer = QueueWriter(q)
        old_stdout = sys.stdout
        sys.stdout = writer
        ok = noink = skipped = 0
        failed = []
        first_out = None
        used = set()
        total = len(files)
        try:
            q.put(("log", "共 %d 个文件 | 输出=%s | 清晰度=%ddpi\n\n" % (total, mode, dpi)))
            for i, src in enumerate(files):
                if self.cancel_flag:
                    for j in range(i, total):
                        q.put(("status", (j, "已取消")))
                    q.put(("log", "\n已中止，剩余 %d 个文件未处理。\n" % (total - i)))
                    break
                q.put(("status", (i, "转换中")))
                q.put(("progress", (i, total, "正在处理 %d / %d" % (i + 1, total))))
                q.put(("log", "[%d/%d] %s\n" % (i + 1, total, src.name)))
                out_dir = core.out_dir_for(src, out_root, total, mode)
                stem = core.unique_stem(src.stem, used)
                png_prefix = (stem + "_") if (out_root and mode != "replace") else ""
                done = core.has_result(src, out_root, total, mode, stem)
                if skip and done and mode != "slide":
                    q.put(("log", "  已转换过，跳过\n\n"))
                    q.put(("status", (i, "已跳过")))
                    skipped += 1
                    continue
                try:
                    if mode == "slide":
                        core.export_slides(src, out_dir, dpi, "auto", prefix=png_prefix)
                    produced = core.process(src, out_dir, dpi, mode, "auto",
                                            out_stem=stem, png_prefix=png_prefix)
                    if produced:
                        ok += 1
                        if first_out is None:
                            first_out = out_dir
                        q.put(("status", (i, "完成")))
                    elif mode in ("replace", "both"):
                        dst = out_dir / (stem + ".pptx")
                        if dst.resolve() == Path(src).resolve():
                            dst = out_dir / (stem + " (转换版).pptx")
                        shutil.copyfile(src, dst)
                        noink += 1
                        if first_out is None:
                            first_out = out_dir
                        q.put(("log", "  没有笔迹，已原样复制到：%s\n" % dst.name))
                        q.put(("status", (i, "无笔迹(已复制)")))
                    else:
                        noink += 1
                        try:
                            if out_dir.exists() and not any(out_dir.iterdir()):
                                out_dir.rmdir()
                        except OSError:
                            pass
                        q.put(("status", (i, "没有笔迹")))
                except Exception as exc:
                    failed.append((src, str(exc)))
                    q.put(("log", "  [失败] %s: %s\n" % (type(exc).__name__, exc)))
                    q.put(("log", traceback.format_exc()))
                    q.put(("status", (i, "失败")))
                q.put(("log", "\n"))
                q.put(("progress", (i + 1, total, "已完成 %d / %d" % (i + 1, total))))
        finally:
            sys.stdout = old_stdout
            try:
                core.close_renderer()
            except Exception:
                pass
            q.put(("done", dict(ok=ok, noink=noink, skipped=skipped,
                                failed=failed, out=first_out)))

    def finish(self, res):
        self.running = False
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        if res["out"]:
            self.last_out = res["out"]
            self.open_btn.configure(state="normal")
        self.prog.set(1)
        txt = "成功 %d · 无笔迹 %d · 跳过 %d · 失败 %d" % (
            res["ok"], res["noink"], res["skipped"], len(res["failed"]))
        self.status_label.configure(text=txt)
        self.write_log("─" * 52 + "\n")
        self.write_log("完成：" + txt + "\n")
        if res["failed"]:
            for s, e in res["failed"]:
                self.write_log("  失败：%s（%s）\n" % (s, e[:100]))
        self.write_log("─" * 52 + "\n")

    def on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(APP_TITLE, "还在转换中，确定要退出吗？"):
                return
        if self._pump_job:
            try:
                self.root.after_cancel(self._pump_job)
            except Exception:
                pass
        self.root.destroy()


def main():
    _enable_dpi_again()
    root = ctk.CTk()
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())