# -*- coding: utf-8 -*-
"""PPT 笔迹转 PNG —— 图形界面（CustomTkinter 版，支持批量与指令栏）

双击 exe 即可使用；核心转换逻辑在 ppt_ink2png.py 里。
命令行用法：PPT笔迹转PNG.exe --help
"""
import ctypes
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

# ---------------- 配色 ----------------
BG = "#F3F5FA"
CARD = "#FFFFFF"
CARD_BORDER = "#E3E8F3"
TEXT = "#1B2030"
MUTED = "#7B8398"
SOFT = "#EEF1F8"
SOFT_HOVER = "#E2E7F4"
ACCENT = "#4C6BEF"
ACCENT_HOVER = "#3B58D9"
ACCENT_SOFT = "#E6EBFF"
SUCCESS = "#17A673"
WARN = "#D98E04"
DANGER = "#DC4C4C"
LOG_BG = "#141824"
LOG_FG = "#D8DDEC"

MODE_LABELS = {
    "笔迹 PNG + 替换 PPT": "both",
    "只要笔迹 PNG": "extract",
    "只要替换 PPT": "replace",
    "整页 PNG": "slide",
}
MODE_BY_VALUE = {v: k for k, v in MODE_LABELS.items()}

DPI_CHOICES = {
    "150 dpi · 快速": 150,
    "240 dpi · 推荐": 240,
    "300 dpi · 高清": 300,
    "400 dpi · 极致": 400,
    "600 dpi · 印刷级": 600,
}

STATUS_COLOR = {
    "完成": SUCCESS,
    "无笔迹(已复制)": WARN,
    "没有笔迹": WARN,
    "已跳过": MUTED,
    "失败": DANGER,
    "已取消": MUTED,
    "转换中": ACCENT,
    "等待": MUTED,
}

HELP_LINES = [
    "可用指令：",
    "  add <文件或文件夹>     添加 PPT（忽略引号，多个用 ; 分隔）",
    "  mode both|extract|replace|slide   切换输出内容",
    "  dpi <150-600>         设置清晰度",
    "  out <目录> | out clear         设置 / 清空输出位置",
    "  recursive on|off      文件夹是否含子文件夹",
    "  skip on|off           是否跳过已转换的文件",
    "  list                  检查已添加文件的笔迹页数",
    "  start                 开始转换",
    "  stop                  中止转换（当前文件完成后停止）",
    "  open                  打开输出目录",
    "  clear                 清空文件列表",
    "  help                  显示本帮助",
]


def _enable_dpi_again():
    """customtkinter 初始化前后都保证 DPI 感知"""
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(2)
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

        root.title(APP_TITLE)
        root.geometry("1100x820")
        root.minsize(960, 720)
        self.ui_scale = max(1.0, float(root.winfo_fpixels("1i")) / 96.0)
        root.configure(fg_color=BG)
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

        self._build_header()
        self._build_footer()
        self._build_body()
        self._setup_tree_style()

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._pump_job = root.after(80, self.pump)
        self.refresh_tree()
        self._place_window()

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

    # ================= 界面搭建 =================
    def _build_header(self):
        head = ctk.CTkFrame(self.root, fg_color="transparent")
        head.pack(fill="x", padx=22, pady=(12, 6))

        left = ctk.CTkFrame(head, fg_color="transparent")
        left.pack(side="left")
        title_row = ctk.CTkFrame(left, fg_color="transparent")
        title_row.pack(anchor="w")
        ctk.CTkLabel(title_row, text="PPT 笔迹转 PNG", font=self.f_title,
                     text_color=TEXT).pack(side="left")
        ctk.CTkLabel(title_row, text=" v%s " % VERSION, font=self.f_small,
                     text_color=ACCENT, fg_color=ACCENT_SOFT, corner_radius=8,
                     height=22).pack(side="left", padx=(8, 0), pady=(4, 0))
        ctk.CTkLabel(left, text="把手写批注抠成透明底 PNG，并把笔迹替换成图片，效果与原稿一致",
                     font=self.f_sub, text_color=MUTED).pack(anchor="w", pady=(2, 0))

        ctk.CTkButton(head, text="关于", width=64, height=30, corner_radius=8,
                      fg_color=SOFT, hover_color=SOFT_HOVER, text_color=TEXT,
                      font=self.f_small, command=self.show_about).pack(side="right")

    def _card(self, parent, title=None, expand=False):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14,
                            border_width=1, border_color=CARD_BORDER)
        card.pack(fill="both" if expand else "x", expand=expand, padx=22, pady=(0, 12))
        if title:
            row = ctk.CTkFrame(card, fg_color="transparent")
            row.pack(fill="x", padx=16, pady=(9, 2))
            ctk.CTkLabel(row, text=title, font=self.f_h, text_color=TEXT).pack(side="left")
        return card

    def _sec_btn(self, parent, text, command, width=96):
        return ctk.CTkButton(parent, text=text, width=width, height=32, corner_radius=9,
                             fg_color=SOFT, hover_color=SOFT_HOVER, text_color=TEXT,
                             font=self.f_body, command=command)

    def _build_body(self):
        body = ctk.CTkFrame(self.root, fg_color="transparent")
        body.pack(fill="both", expand=True)

        # ---------- 文件列表 ----------
        card = self._card(body, "文件列表", expand=True)

        bar = ctk.CTkFrame(card, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkButton(bar, text="＋ 添加文件", width=108, height=32, corner_radius=9,
                      fg_color=ACCENT, hover_color=ACCENT_HOVER, text_color="white",
                      font=self.f_btn, command=self.add_files).pack(side="left")
        self._sec_btn(bar, "添加文件夹", self.add_folder, 104).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "移除选中", self.remove_selected, 92).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "清空", self.clear_all, 68).pack(side="left", padx=(8, 0))
        self._sec_btn(bar, "检查笔迹", self.check_list, 92).pack(side="left", padx=(8, 0))
        self.count_label = ctk.CTkLabel(bar, text="还没有添加文件", font=self.f_small,
                                        text_color=MUTED)
        self.count_label.pack(side="right")

        wrap = tk.Frame(card, bg=CARD, highlightthickness=0)
        wrap.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        sc = self.ui_scale
        cols = ("name", "meta", "status")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended",
                                 style="Ink.Treeview", height=4)
        self.tree.heading("name", text="文件", anchor="w")
        self.tree.heading("meta", text="笔迹", anchor="w")
        self.tree.heading("status", text="状态", anchor="w")
        self.tree.column("name", width=int(600 * sc), minwidth=int(300 * sc), anchor="w")
        self.tree.column("meta", width=int(170 * sc), minwidth=int(140 * sc), anchor="w", stretch=False)
        self.tree.column("status", width=int(120 * sc), minwidth=int(100 * sc), anchor="w", stretch=False)
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<Delete>", lambda e: self.remove_selected())

        self.empty_label = ctk.CTkLabel(
            wrap, text="把 pptx 文件或整个文件夹添加进来\n支持批量，一次转换几十上百份课件",
            font=self.f_sub, text_color=MUTED, justify="center")

        # ---------- 转换设置 ----------
        card2 = self._card(body, "转换设置")
        r1 = ctk.CTkFrame(card2, fg_color="transparent")
        r1.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(r1, text="输出内容", font=self.f_body, text_color=TEXT,
                     width=64, anchor="w").pack(side="left")
        self.mode_seg = ctk.CTkSegmentedButton(
            r1, values=list(MODE_LABELS.keys()), height=32, corner_radius=9,
            font=self.f_body, fg_color=SOFT, selected_color="#D5DFFF",
            selected_hover_color="#C7D4FF", unselected_color=SOFT,
            unselected_hover_color=SOFT_HOVER, text_color=TEXT,
            command=self._on_mode_change)
        self.mode_seg.set("笔迹 PNG + 替换 PPT")
        self.mode_seg.pack(side="left")

        ctk.CTkLabel(r1, text="清晰度", font=self.f_body, text_color=TEXT,
                     width=56, anchor="w").pack(side="left", padx=(18, 0))
        self.dpi_menu = ctk.CTkOptionMenu(
            r1, values=list(DPI_CHOICES.keys()), width=148, height=32, corner_radius=9,
            font=self.f_body, dropdown_font=self.f_body, fg_color=SOFT,
            button_color=SOFT, button_hover_color=SOFT_HOVER, text_color=TEXT,
            dropdown_fg_color=CARD, dropdown_hover_color=SOFT, dropdown_text_color=TEXT)
        self.dpi_menu.set("240 dpi · 推荐")
        self.dpi_menu.pack(side="left")

        r2 = ctk.CTkFrame(card2, fg_color="transparent")
        r2.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(r2, text="输出位置", font=self.f_body, text_color=TEXT,
                     width=64, anchor="w").pack(side="left")
        self.out_entry = ctk.CTkEntry(
            r2, height=32, corner_radius=9, font=self.f_body, fg_color="#FAFBFE",
            border_color=CARD_BORDER, border_width=1, text_color=TEXT,
            placeholder_text="留空 = 在每个 PPT 旁边生成输出文件夹", placeholder_text_color="#A0A7B8")
        self.out_entry.pack(side="left", fill="x", expand=True)
        self._sec_btn(r2, "浏览…", self.pick_out, 64).pack(side="left", padx=(8, 0))

        r3 = ctk.CTkFrame(card2, fg_color="transparent")
        r3.pack(fill="x", padx=16, pady=(0, 9))
        self.recursive_var = tk.BooleanVar(value=False)
        self.skip_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(r3, text="文件夹含子文件夹", variable=self.recursive_var,
                        font=self.f_body, text_color=TEXT, fg_color=ACCENT,
                        hover_color=ACCENT_HOVER, border_color="#B8C0D6",
                        checkbox_width=18, checkbox_height=18, corner_radius=5,
                        border_width=2, checkmark_color="white").pack(side="left")
        ctk.CTkCheckBox(r3, text="跳过已经转换过的文件", variable=self.skip_var,
                        font=self.f_body, text_color=TEXT, fg_color=ACCENT,
                        hover_color=ACCENT_HOVER, border_color="#B8C0D6",
                        checkbox_width=18, checkbox_height=18, corner_radius=5,
                        border_width=2, checkmark_color="white").pack(side="left", padx=(18, 0))

        # ---------- 指令栏 ----------
        card3 = self._card(body)
        r4 = ctk.CTkFrame(card3, fg_color="transparent")
        r4.pack(fill="x", padx=16, pady=(9, 2))
        ctk.CTkLabel(r4, text="指令", font=self.f_h, text_color=TEXT).pack(side="left")
        self.cmd_entry = ctk.CTkEntry(
            r4, height=32, corner_radius=9, font=self.f_mono, fg_color="#FAFBFE",
            border_color=CARD_BORDER, border_width=1, text_color=TEXT,
            placeholder_text="add E:\\数学    mode replace    dpi 300    out D:\\导出    start    help",
            placeholder_text_color="#A0A7B8")
        self.cmd_entry.pack(side="left", fill="x", expand=True, padx=(10, 8))
        self.cmd_entry.bind("<Return>", lambda e: self.exec_command())
        self._sec_btn(r4, "执行", self.exec_command, 60).pack(side="left")
        ctk.CTkLabel(card3, text="指令：add / mode / dpi / out / recursive / skip / list / start / stop / open / clear / help",
                     font=self.f_small, text_color=MUTED).pack(anchor="w", padx=16, pady=(0, 8))

    def _build_footer(self):
        foot = ctk.CTkFrame(self.root, fg_color="transparent")
        foot.pack(side="bottom", fill="x", padx=22, pady=(0, 12))

        prow = ctk.CTkFrame(foot, fg_color="transparent")
        prow.pack(fill="x", pady=(0, 8))
        self.prog = ctk.CTkProgressBar(prow, height=8, corner_radius=4, fg_color="#E1E6F3",
                                       progress_color=ACCENT)
        self.prog.set(0)
        self.prog.pack(side="left", fill="x", expand=True)
        self.status_label = ctk.CTkLabel(prow, text="就绪", font=self.f_small,
                                         text_color=MUTED, width=180, anchor="e")
        self.status_label.pack(side="left", padx=(12, 10))
        self.open_btn = self._sec_btn(prow, "打开输出目录", self.open_output, 104)
        self.open_btn.configure(state="disabled")
        self.open_btn.pack(side="left", padx=(0, 8))
        self.stop_btn = ctk.CTkButton(prow, text="停止", width=64, height=34, corner_radius=9,
                                      fg_color="#FDECEC", hover_color="#FAD9D9", text_color=DANGER,
                                      font=self.f_btn, command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=(0, 8))
        self.start_btn = ctk.CTkButton(prow, text="开始转换", width=112, height=34, corner_radius=9,
                                       fg_color=ACCENT, hover_color=ACCENT_HOVER,
                                       text_color="white", font=self.f_btn, command=self.start)
        self.start_btn.pack(side="left")

        self.log = ctk.CTkTextbox(foot, height=90, corner_radius=12, fg_color=LOG_BG,
                                  text_color=LOG_FG, font=self.f_mono, wrap="word",
                                  border_width=0, activate_scrollbars=True)
        self.log.pack(fill="both", expand=True)
        self.log.configure(state="disabled")

    def _setup_tree_style(self):
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        sc = self.ui_scale
        st.configure("Ink.Treeview", background=CARD, fieldbackground=CARD, foreground=TEXT,
                     borderwidth=0, relief="flat", rowheight=int(32 * sc),
                     font=(FONT, -int(13 * sc)))
        st.configure("Ink.Treeview.Heading", background="#F1F4FA", foreground=MUTED,
                     borderwidth=0, relief="flat", font=(FONT, -int(12 * sc), "bold"),
                     padding=(int(6 * sc), int(6 * sc)))
        st.map("Ink.Treeview.Heading", background=[("active", "#E8ECF6")])
        st.map("Ink.Treeview", background=[("selected", ACCENT_SOFT)],
               foreground=[("selected", TEXT)])
        st.layout("Ink.Treeview", [("Ink.Treeview.treearea", {"sticky": "nswe"})])

    # ================= 文件管理 =================
    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, p in enumerate(self.files):
            st = self.status[i] if i < len(self.status) else "等待"
            meta = self.meta.get(str(p), "—")
            self.tree.insert("", "end", iid=str(i), values=(str(p), meta, st),
                             tags=(st,))
        for name, color in STATUS_COLOR.items():
            self.tree.tag_configure(name, foreground=color)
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
            "开源协议：MIT License" % VERSION)

    # ================= 选项读取 =================
    def current_mode(self):
        return MODE_LABELS.get(self.mode_seg.get(), "both")

    def _on_mode_change(self, _value=None):
        pass

    def current_dpi(self):
        return DPI_CHOICES.get(self.dpi_menu.get(), 240)

    # ================= 指令栏 =================
    def write_log(self, s):
        self.log.configure(state="normal")
        self.log.insert("end", s)
        self.log.see("end")
        self.log.configure(state="disabled")

    def exec_command(self, text=None):
        raw = (text if text is not None else self.cmd_entry.get()).strip()
        if not raw:
            return
        if text is None:
            self.cmd_entry.delete(0, "end")
        self.write_log("> %s\n" % raw)
        parts = raw.split(None, 1)
        cmd = parts[0].lower()
        arg = parts[1].strip() if len(parts) > 1 else ""

        if cmd in ("help", "?"):
            self.write_log("\n".join(HELP_LINES) + "\n")
        elif cmd in ("add", "addfolder"):
            if not arg:
                self.write_log("用法：add <文件或文件夹>\n")
            else:
                for one in [a.strip().strip('"') for a in arg.split(";") if a.strip()]:
                    self.add_paths([one], self.recursive_var.get())
        elif cmd == "mode":
            mapping = {"both": "笔迹 PNG + 替换 PPT", "extract": "只要笔迹 PNG",
                       "replace": "只要替换 PPT", "slide": "整页 PNG"}
            if arg.lower() in mapping:
                self.mode_seg.set(mapping[arg.lower()])
                self.write_log("输出内容 → %s\n" % mapping[arg.lower()])
            else:
                self.write_log("用法：mode both|extract|replace|slide\n")
        elif cmd == "dpi":
            try:
                v = int(arg)
                label = next((k for k, n in DPI_CHOICES.items() if n == v), None)
                if label is None and 96 <= v <= 600:
                    DPI_CHOICES["%d dpi · 自定义" % v] = v
                    self.dpi_menu.configure(values=list(DPI_CHOICES.keys()))
                    label = "%d dpi · 自定义" % v
                if label:
                    self.dpi_menu.set(label)
                    self.write_log("清晰度 → %d dpi\n" % v)
                else:
                    self.write_log("清晰度范围 96~600\n")
            except ValueError:
                self.write_log("用法：dpi 240\n")
        elif cmd == "out":
            if arg.lower() in ("clear", "none", ""):
                self.out_entry.delete(0, "end")
                self.write_log("输出位置 → 留空（每个 PPT 旁边生成文件夹）\n")
            else:
                self.out_entry.delete(0, "end")
                self.out_entry.insert(0, arg.strip('"'))
                self.write_log("输出位置 → %s\n" % self.out_entry.get())
        elif cmd in ("recursive", "skip"):
            var = self.recursive_var if cmd == "recursive" else self.skip_var
            var.set(arg.lower() in ("on", "1", "true", "yes"))
            self.write_log("%s → %s\n" % (cmd, "开" if var.get() else "关"))
        elif cmd == "list":
            self.check_list()
            self.write_log("已刷新 %d 个文件的笔迹检查结果。\n" % len(self.files))
        elif cmd in ("start", "run"):
            self.start()
        elif cmd == "stop":
            self.stop()
        elif cmd == "open":
            self.open_output()
        elif cmd == "clear":
            self.clear_all()
        elif cmd in ("version", "ver"):
            self.write_log("%s v%s — MIT License\n" % (APP_TITLE, VERSION))
        else:
            self.write_log("未知指令：%s（输入 help 查看全部指令）\n" % cmd)

    # ================= 转换流程 =================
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
                    self.prog.set(cur / total if total else 0)
                    self.status_label.configure(text=label)
                elif kind == "done":
                    self.finish(payload)
        except queue.Empty:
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


def _attach_console():
    """让无控制台的 exe 在 cmd 里调用时也能把日志打到父控制台（失败则写临时日志）"""
    try:
        if ctypes.windll.kernel32.AttachConsole(-1):
            sys.stdout = open("CONOUT$", "w", encoding="utf-8", buffering=1, errors="replace")
            sys.stderr = open("CONOUT$", "w", encoding="utf-8", buffering=1, errors="replace")
            return
    except Exception:
        pass
    try:
        import tempfile
        p = Path(tempfile.gettempdir()) / "ppt_ink2png_last.log"
        sys.stdout = open(p, "w", encoding="utf-8", buffering=1, errors="replace")
        sys.stderr = sys.stdout
    except Exception:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
        sys.stderr = sys.stdout


def main():
    argv = sys.argv[1:]
    # 带参数（或显式 --cli）就走命令行；双击无参数则打开界面
    if argv and argv[0].lower() not in ("--gui", "-g"):
        if argv[0].lower() in ("--cli", "-c"):
            argv = argv[1:]
        if not argv:
            argv = ["--help"]
        if sys.stdout is None:
            _attach_console()
        return core.main(argv)

    _enable_dpi_again()
    ctk.set_appearance_mode("light")
    root = ctk.CTk()
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())