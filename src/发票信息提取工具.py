# -*- coding: utf-8 -*-
# SPDX-FileCopyrightText: 2026 Jake-Ranch and contributors
# SPDX-License-Identifier: MIT
"""
发票信息提取工具.py —— 图形界面版：把 PDF 发票批量读成表格，可导出 Excel / CSV / JSON / 合并 PDF

双击即用（已用 PyInstaller 打包成 `发票信息提取工具.exe`，无需安装 Python）。

界面
====
    [选择发票 PDF…] [选择文件夹…] [清空]
    [开票日期 从 YYYY-MM-DD 至今] [应用] [全部] [☑ 自动去重]
    [记录未勾选为无法报销]（锁定发票勾选前需确认）
    [明细/汇总表右键：列入无法报销并锁定 / 删除无法报销关键词]
    ┌ 发票汇总 ┐ ┌ 商品明细 ┐ ┌ 运行日志 ┐
    │ 每张发票一行：号码/日期/商品名称/金额/来源 │ 每个商品一行 │ 过程信息 │
    └───────────┘ └────────────┘ └───────────┘
    共 N 张发票 / M 条明细 / 价税合计 ¥xxx
    [复制表格] [导出 Excel] [导出 CSV] [四类合并 PDF] [500以上 PDF] [导出分类规则] [打开 PDF]

· 支持把 PDF 直接拖进窗口；
· 支持一个 PDF 里合并了多张发票（逐页识别）；
· 同一发票号码自动只保留一张（可取消勾选，重复的标红）；
· 开票日期填起始日，只保留该日至今的发票；留空=全部；
· 勾选后可按四类分别合并成四个 PDF，按所选顺序（默认金额从小到大）排序，输出到 PDF 所在文件夹；
· 「无法报销」商品（手机/手机膜/鼠标等）不进库单、自动锁定；关键词维护在规则表；
· 未勾选发票可记录为无法报销关键词，直接追加到「无法报销」规则，下次自动锁定不勾选；
· 明细表/汇总表右键商品可「列入无法报销并锁定」或「删除无法报销关键词」，自动追加/删除关键词、锁定/解锁发票，并自动更新规则表 xlsx；
· 判不出分类的空白商品：实物自动记为「实体材料」，其他空白默认「横向专用材料费」，不再出现未分类；

命令行（方便自动化 / 自检）
==========================
    发票信息提取工具.exe --selftest <发票目录或PDF> [--out <输出目录>]
"""

from __future__ import annotations

import os
import queue
import shutil
import sys
import threading
import time
import traceback
import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import 发票提取核心 as core  # noqa: E402
import 入库单导出 as word_export  # noqa: E402
import 分类规则导出 as rules_export  # noqa: E402

try:  # 拖拽支持（打包时由 PyInstaller 的 tkinterdnd2 hook 自动带上 tkdnd）
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _HAS_DND = True
except Exception:                                   # noqa: BLE001
    DND_FILES = None                                # type: ignore
    TkinterDnD = None                               # type: ignore
    _HAS_DND = False

PDF_GROUP_KEYS = ("横向专用材料", "纵向专用材料", "横向测试加工", "纵向测试加工")
SORT_OPTIONS = {
    "金额 从小到大": "amount_asc",
    "金额 从大到小": "amount_desc",
    "开票日期 从早到晚": "date_asc",
    "开票日期 从晚到早": "date_desc",
}
APP_TITLE = "发票信息提取"
APP_SUB = "PDF 发票 → 结构化信息（号码 / 日期 / 购销方 / 明细 / 价税合计）"
FONT = "Microsoft YaHei UI"
MONO = "Consolas"

BG = "#f3f5f9"
CARD = "#ffffff"
INK = "#1f2328"
MUTED = "#667085"
LINE = "#e3e8f0"
PRIMARY = "#2f5597"
PRIMARY_DARK = "#24457c"
ACCENT = "#c55a11"
WARN_BG = "#fff4e2"
DUP_BG = "#ffe9e9"


# ----------------------------------------------------------------------------
# 小工具
# ----------------------------------------------------------------------------
def app_dir() -> str:
    """exe 所在目录（打包后）/ 脚本所在目录。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def bundle_dir() -> str:
    """PyInstaller 解包目录（单文件 exe 运行时才有效）。"""
    return getattr(sys, "_MEIPASS", app_dir())


def resource_path(name: str) -> str | None:
    for d in (app_dir(), bundle_dir()):
        p = os.path.join(d, name)
        if os.path.isfile(p):
            return p
    return None


def config_dir() -> str:
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, "发票信息提取")
    try:
        os.makedirs(d, exist_ok=True)
    except OSError:
        d = app_dir()
    return d


def default_template() -> str:
    """
    入库单模板的稳定路径：
      ① 程序旁边的 空白模板.docx（脚本/绿色版用这个，可直接改）；
      ② 否则把打包进 exe 的模板复制到配置目录，以后一直用这份
         （exe 解包目录是临时目录，不能直接把那里当模板路径）。
    """
    local = os.path.join(app_dir(), "空白模板.docx")
    if os.path.isfile(local):
        return local
    cfg = os.path.join(config_dir(), "空白模板.docx")
    if not os.path.isfile(cfg):
        src = resource_path("空白模板.docx")
        if src:
            try:
                shutil.copy2(src, cfg)
            except OSError:
                return src
    return cfg if os.path.isfile(cfg) else (resource_path("空白模板.docx") or local)


def bootstrap_base_files() -> None:
    """首次运行：把安装包旁边的分类规则/规则表复制到配置目录。"""
    cfg = config_dir()
    for name in ("分类规则.json", "发票分类判断规则.xlsx"):
        dst = os.path.join(cfg, name)
        if os.path.isfile(dst):
            continue
        for d in (app_dir(), bundle_dir()):
            src = os.path.join(d, name)
            if os.path.isfile(src):
                try:
                    shutil.copy2(src, dst)
                except OSError:
                    pass
                break


def load_config() -> dict:
    p = os.path.join(config_dir(), "设置.json")
    try:
        import json
        with open(p, "r", encoding="utf-8") as fp:
            data = json.load(fp)
        return data if isinstance(data, dict) else {}
    except Exception:                               # noqa: BLE001
        return {}


def save_config(data: dict) -> None:
    import json
    p = os.path.join(config_dir(), "设置.json")
    try:
        with open(p, "w", encoding="utf-8") as fp:
            json.dump(data, fp, ensure_ascii=False, indent=2)
    except OSError:
        pass


def set_dpi_aware() -> None:
    """让窗口在高分屏上不发虚。"""
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)   # Win 8.1+
        except Exception:                                    # noqa: BLE001
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:                                        # noqa: BLE001
        pass


def open_path(path: str) -> None:
    """用系统默认程序打开文件/文件夹。"""
    try:
        os.startfile(path)                       # noqa: S606  (Windows)
    except OSError as e:
        messagebox.showerror(APP_TITLE, "打不开：\n%s\n\n%s" % (path, e))


def scan_folder(folder: str) -> tuple:
    """只扫本层 *.pdf；子文件夹忽略（避免把已报销的重复算进来）。"""
    files, subs = [], []
    try:
        names = sorted(os.listdir(folder))
    except OSError:
        return [], []
    for n in names:
        p = os.path.join(folder, n)
        if os.path.isdir(p):
            subs.append(n)
        elif n.lower().endswith(".pdf"):
            files.append(p)
    return files, subs


# ----------------------------------------------------------------------------
# 主窗口
# ----------------------------------------------------------------------------
class App:
    def __init__(self, root, initial_paths=None):
        self.root = root
        bootstrap_base_files()
        self.cfg = load_config()
        self.files = []
        self.raw_invoices = []
        self.invoices = []
        self.detail_rows = []
        self.dedup_var = tk.BooleanVar(value=True)
        self.date_var = tk.StringVar(value="")
        self.filter_info_var = tk.StringVar(value="")
        self.rules_xlsx = os.path.join(config_dir(), "发票分类判断规则.xlsx")
        self.classify = None
        self.classify_path = None
        self.busy = False
        self.stop_flag = False
        self._alive = True
        self.queue = queue.Queue()
        self.sort_state = {"summary": (None, False), "detail": (None, False)}
        self.dup_numbers = set()
        self.skipped_files = []
        self.last_export = None
        self._inv_by_iid = {}
        self._row_by_iid = {}
        self._render_queued = False

        # ---- 分类规则：首次运行在配置目录生成一份，方便用户改关键词 ----
        rules, path = core.load_classify_rules(config_dir())
        if path is None:
            rules, path = core.load_classify_rules(app_dir())
        if path is None:
            rules = core.DEFAULT_CLASSIFY
        self.rules = rules
        self.classify_path = path
        self.classify = core.make_classifier(rules)

        self._build_ui()
        self._bind_keys()
        self._poll()

        if initial_paths:
            self.add_paths(initial_paths, autostart=True)
        else:
            self._log("就绪。把 PDF 发票拖进窗口，或点「选择发票 PDF…」。")
            self._set_status("还没有发票 —— 拖入 PDF，或点左上角「选择发票 PDF…」")

    # ------------------------------------------------------------------
    # 界面
    # ------------------------------------------------------------------
    def _build_ui(self):
        root = self.root
        root.title(APP_TITLE)
        root.configure(bg=BG)

        # ★ 高分屏适配：窗口尺寸 / 列宽 / 行高都按 DPI 缩放，
        #   否则 150% 缩放下 Tk 的字号变大而像素尺寸不变，界面会挤成一团。
        s = max(1.0, root.winfo_fpixels("1i") / 96.0)
        self.s = s
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        w = min(int(1380 * s), int(sw * 0.96))
        h = min(int(860 * s), int(sh * 0.90))
        root.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 2)))
        root.minsize(min(int(980 * s), w), min(int(620 * s), h))

        ico = resource_path("发票信息提取.ico")
        if ico:
            try:
                root.iconbitmap(default=ico)
            except Exception:                       # noqa: BLE001
                pass

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:                           # noqa: BLE001
            pass
        style.configure(".", font=(FONT, 9), background=BG, foreground=INK)
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, foreground=INK)
        style.configure("Muted.TLabel", background=BG, foreground=MUTED)
        style.configure("TButton", padding=(int(11 * s), int(5 * s)), font=(FONT, 9))
        style.configure("Primary.TButton", background=PRIMARY, foreground="white",
                        font=(FONT, 10, "bold"), padding=(int(16 * s), int(6 * s)), borderwidth=1)
        style.map("Primary.TButton",
                  background=[("active", PRIMARY_DARK), ("disabled", "#9aa9c4")],
                  foreground=[("disabled", "#eef2f8")])
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", font=(FONT, 10),
                        padding=(int(18 * s), int(7 * s)),
                        background="#e4e9f2", foreground="#3b4453")
        style.map("TNotebook.Tab",
                  background=[("selected", CARD)],
                  foreground=[("selected", PRIMARY)])
        style.configure("Treeview", background=CARD, fieldbackground=CARD,
                        foreground=INK, font=(FONT, 9), rowheight=int(26 * s), borderwidth=0)
        style.configure("Treeview.Heading", font=(FONT, 9, "bold"),
                        background="#e9edf5", foreground="#2a3242",
                        borderwidth=0, padding=(int(4 * s), int(6 * s)))
        style.map("Treeview.Heading", background=[("active", "#dbe3f0")])
        style.configure("TProgressbar", background=PRIMARY, troughcolor="#e4e9f2",
                        borderwidth=0, thickness=int(6 * s))

        # ---------- 顶部标题条 ----------
        banner = tk.Frame(root, bg=PRIMARY, height=int(64 * s))
        banner.pack(fill="x")
        banner.pack_propagate(False)
        tk.Label(banner, text="  " + APP_TITLE, bg=PRIMARY, fg="white",
                 font=(FONT, 15, "bold")).pack(side="left", padx=(int(12 * s), 0),
                                               pady=(int(8 * s), 0))
        tk.Label(banner, text=APP_SUB, bg=PRIMARY, fg="#d7e2f5",
                 font=(FONT, 9)).pack(side="left", padx=(int(10 * s), 0),
                                      pady=(int(14 * s), 0))
        self.dnd_hint = tk.Label(
            banner, text=("支持拖拽 PDF 到窗口" if _HAS_DND else ""),
            bg=PRIMARY, fg="#d7e2f5", font=(FONT, 9))
        self.dnd_hint.pack(side="right", padx=int(16 * s), pady=(int(14 * s), 0))

        # ---------- 工具栏 ----------
        bar = tk.Frame(root, bg=BG)
        bar.pack(fill="x", padx=int(14 * s), pady=(int(10 * s), int(6 * s)))

        self.btn_pick = ttk.Button(bar, text="选择发票 PDF…", style="Primary.TButton",
                                   command=self.pick_files)
        self.btn_pick.pack(side="left")
        ttk.Button(bar, text="选择文件夹…", command=self.pick_folder).pack(
            side="left", padx=int(6 * s))
        ttk.Button(bar, text="清空", command=self.clear_all).pack(side="left")

        self.btn_run = ttk.Button(bar, text="重新提取  F5", command=self.start)
        self.btn_run.pack(side="left", padx=(int(14 * s), 0))
        self.btn_stop = ttk.Button(bar, text="停止", command=self.stop, state="disabled")
        self.btn_stop.pack(side="left", padx=int(4 * s))

        self.count_var = tk.StringVar(value="未选择 PDF")
        tk.Label(bar, textvariable=self.count_var, bg=BG, fg=ACCENT,
                 font=(FONT, 9, "bold")).pack(side="left", padx=int(14 * s))

        # ---------- 去重 / 开票日期筛选 ----------
        fbar = tk.Frame(root, bg=BG)
        fbar.pack(fill="x", padx=int(14 * s), pady=(0, int(6 * s)))
        tk.Label(fbar, text="开票日期：", bg=BG, fg=INK,
                 font=(FONT, 9)).pack(side="left")
        self.date_entry = ttk.Entry(fbar, textvariable=self.date_var, width=12)
        self.date_entry.pack(side="left")
        self.date_entry.bind("<Return>", lambda _e: self.apply_date_filter())
        tk.Label(fbar, text=" 至今（YYYY-MM-DD，留空=全部）", bg=BG, fg=MUTED,
                 font=(FONT, 9)).pack(side="left")
        ttk.Button(fbar, text="应用", command=self.apply_date_filter).pack(
            side="left", padx=(int(6 * s), 0))
        ttk.Button(fbar, text="全部", command=self.clear_date_filter).pack(
            side="left", padx=int(4 * s))
        tk.Checkbutton(fbar, text="自动去重（按发票号码）", variable=self.dedup_var,
                       command=self.reapply_filters, bg=BG, fg=INK,
                       activebackground=BG, activeforeground=INK,
                       selectcolor=CARD, font=(FONT, 9),
                       borderwidth=0, highlightthickness=0).pack(
            side="left", padx=(int(14 * s), 0))
        tk.Label(fbar, textvariable=self.filter_info_var, bg=BG, fg=ACCENT,
                 font=(FONT, 9, "bold")).pack(side="right")

        # ---------- 表格区 ----------
        self.notebook = ttk.Notebook(root)

        self.tab_sum = ttk.Frame(self.notebook, style="Card.TFrame")
        self.tab_detail = ttk.Frame(self.notebook, style="Card.TFrame")
        self.tab_log = ttk.Frame(self.notebook, style="Card.TFrame")
        self.notebook.add(self.tab_sum, text="  发票汇总  ")
        self.notebook.add(self.tab_detail, text="  商品明细  ")
        self.notebook.add(self.tab_log, text="  运行日志  ")

        self.sum_defs = [
            ("pick", "选", 36, "center", False),
            ("lock", "状态", 64, "center", False),
            ("idx", "序号", 48, "center", False),
            ("invoice_no", "发票号码", 150, "w", False),
            ("date", "开票日期", 88, "center", False),
            ("goods", "商品名称", 360, "w", True),
            ("buyer", "购买方", 96, "w", False),
            ("total", "价税合计", 92, "e", True),
            ("items", "明细", 46, "center", True),
            ("source", "来源文件", 180, "w", False),
            ("warn", "提示", 200, "w", False),
        ]

        # 发票汇总页顶部：勾选工具条（只有勾选的发票参与合计/明细/导出/入库单）
        self.sum_bar = tk.Frame(self.tab_sum, bg=CARD)
        self.sum_bar.pack(fill="x", padx=int(8 * s), pady=(int(6 * s), int(2 * s)))
        tk.Label(self.sum_bar, text="勾选参与计算 / 入库的发票：", bg=CARD, fg=MUTED,
                 font=(FONT, 9)).pack(side="left")
        ttk.Button(self.sum_bar, text="全选", width=6,
                   command=lambda: self.set_all_checked(True)).pack(
            side="left", padx=(int(6 * s), 0))
        ttk.Button(self.sum_bar, text="全不选", width=7,
                   command=lambda: self.set_all_checked(False)).pack(
            side="left", padx=int(4 * s))
        ttk.Button(self.sum_bar, text="反选", width=6,
                   command=lambda: self.set_all_checked(None)).pack(
            side="left", padx=int(4 * s))
        self.pick_var = tk.StringVar(value="已勾选 0/0 张")
        tk.Label(self.sum_bar, textvariable=self.pick_var, bg=CARD, fg=PRIMARY,
                 font=(FONT, 9, "bold")).pack(side="left", padx=int(10 * s))
        self.btn_record = ttk.Button(self.sum_bar, text="记录未勾选为无法报销",
                                     command=self.record_unchecked)
        self.btn_record.pack(side="left", padx=(int(14 * s), 0))
        self.btn_record.state(["disabled"])

        self.tree_sum = self._make_tree(self.tab_sum, self.sum_defs, "summary")

        self.detail_defs = [
            ("index", "序号", 48, "center", False),
            ("invoice_no", "发票号码", 150, "w", False),
            ("date", "开票日期", 86, "center", False),
            ("seller", "销售方", 160, "w", False),
            ("name", "品名", 230, "w", False),
            ("remark", "分类", 110, "w", False),
            ("spec", "型号（规格）", 130, "w", False),
            ("unit", "单位", 46, "center", False),
            ("qty", "数量", 56, "e", True),
            ("price", "单价", 80, "e", True),
            ("amount", "金额", 82, "e", True),
            ("rate", "税率", 54, "center", False),
            ("tax", "税额", 72, "e", True),
            ("subtotal", "小计", 84, "e", True),
            ("source", "来源文件", 170, "w", False),
        ]
        self.tree_detail = self._make_tree(self.tab_detail, self.detail_defs, "detail")

        # 汇总表：单击最左边的“选”列勾选/取消；双击其它列才打开 PDF
        for _tree in (self.tree_sum, self.tree_detail):
            _tree.bind("<Double-1>", self._on_tree_double)
        self.tree_sum.bind("<Button-1>", self._on_sum_click, add="+")
        self.tree_detail.bind("<Button-3>", self._on_detail_context)
        self.tree_sum.bind("<Button-3>", self._on_summary_context)

        # 日志
        logf = tk.Frame(self.tab_log, bg="#1e1e1e")
        logf.pack(fill="both", expand=True)
        self.logo = tk.Text(logf, wrap="none", font=(MONO, 9), background="#1e1e1e",
                            foreground="#d4d4d4", insertbackground="#d4d4d4",
                            borderwidth=0, padx=8, pady=6)
        sb = ttk.Scrollbar(logf, orient="vertical", command=self.logo.yview)
        self.logo.configure(yscrollcommand=sb.set)
        self.logo.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.logo.tag_configure("warn", foreground="#ffcc80")
        self.logo.tag_configure("err", foreground="#ff8a80")
        self.logo.tag_configure("ok", foreground="#8fd694")

        # 空状态不覆盖在表格上（place 出来的子控件会破坏 notebook 页的重绘，
        # 实测会在启动时留下表头残影），只用状态栏提示。

        # ---------- 统计条 ----------
        stats = tk.Frame(root, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        row1 = tk.Frame(stats, bg=CARD)
        row1.pack(fill="x")
        row2 = tk.Frame(stats, bg=CARD)
        row2.pack(fill="x")
        row3 = tk.Frame(stats, bg=CARD)
        row3.pack(fill="x")
        row4 = tk.Frame(stats, bg=CARD)
        row4.pack(fill="x")
        self.stat_count = tk.StringVar(value="发票 0 张 / 明细 0 条")
        self.stat_total = tk.StringVar(value="总费用（可报销） ¥0.00")
        self.stat_lat_groups = tk.StringVar(
            value="横向专用材料费 ¥0.00　横向测试加工费 ¥0.00")
        self.stat_long_groups = tk.StringVar(
            value="纵向专用材料费 ¥0.00　纵向测试加工费 ¥0.00")
        self.stat_split = tk.StringVar(value="不含税 ¥0.00　税额 ¥0.00")
        self.stat_notes = tk.StringVar(value="")
        self.stat_extra = tk.StringVar(value="")
        self.stat_material = tk.StringVar(value="材料合计（进材料入库单） ¥0.00")
        tk.Label(row1, textvariable=self.stat_count, bg=CARD, fg=INK,
                 font=(FONT, 10, "bold")).pack(side="left", padx=(int(12 * s), int(14 * s)),
                                               pady=(int(6 * s), int(2 * s)))
        tk.Label(row1, textvariable=self.stat_total, bg=CARD, fg=PRIMARY,
                 font=(FONT, 12, "bold")).pack(side="left", padx=(0, int(14 * s)),
                                               pady=(int(4 * s), int(2 * s)))
        tk.Label(row1, textvariable=self.stat_split, bg=CARD, fg=MUTED,
                 font=(FONT, 9)).pack(side="left", pady=(int(6 * s), int(2 * s)))
        tk.Label(row1, textvariable=self.stat_notes, bg=CARD, fg=ACCENT,
                 font=(FONT, 9)).pack(side="right", padx=int(12 * s),
                                      pady=(int(6 * s), int(2 * s)))
        tk.Label(row2, textvariable=self.stat_lat_groups, bg=CARD, fg=INK,
                 font=(FONT, 9, "bold")).pack(side="left", padx=int(12 * s),
                                              pady=(0, int(2 * s)))
        tk.Label(row3, textvariable=self.stat_long_groups, bg=CARD, fg=INK,
                 font=(FONT, 9, "bold")).pack(side="left", padx=int(12 * s),
                                              pady=(0, int(2 * s)))
        tk.Label(row4, textvariable=self.stat_material, bg=CARD, fg=PRIMARY,
                 font=(FONT, 9, "bold")).pack(side="left", padx=(int(12 * s), int(12 * s)),
                                              pady=(0, int(5 * s)))
        tk.Label(row4, textvariable=self.stat_extra, bg=CARD, fg=ACCENT,
                 font=(FONT, 8)).pack(side="left", padx=(0, int(12 * s)),
                                      pady=(0, int(5 * s)))

        # ---------- 状态栏（进度） ----------
        status = tk.Frame(root, bg="#e9edf5")
        self.status_var = tk.StringVar(value="就绪")
        tk.Label(status, textvariable=self.status_var, bg="#e9edf5", fg="#3b4453",
                 font=(FONT, 9), anchor="w").pack(side="left", fill="x", expand=True,
                                                  padx=int(12 * s), pady=int(4 * s))
        self.progress = ttk.Progressbar(status, mode="determinate", length=int(220 * s))
        self.progress.pack(side="right", padx=int(12 * s), pady=int(4 * s))

        # ---------- 底部按钮 ----------
        bottom = tk.Frame(root, bg=BG)
        self.btn_word = ttk.Button(bottom, text="生成入库单 Word…  Ctrl+W",
                                   style="Primary.TButton", command=self.export_word)
        self.btn_word.pack(side="left")
        self.btn_word.state(["disabled"])
        self.btn_pdf = ttk.Button(bottom, text="导出 四类合并 PDF…  Ctrl+P", command=self.export_pdf)
        self.btn_pdf.pack(side="left", padx=(int(8 * s), 0))
        self.btn_pdf.state(["disabled"])
        self.btn_pdf500 = ttk.Button(bottom, text="导出500以上 PDF…", command=self.export_pdf_500)
        self.btn_pdf500.pack(side="left", padx=(int(8 * s), 0))
        self.btn_pdf500.state(["disabled"])
        self.btn_rules = ttk.Button(bottom, text="导出分类规则 xlsx…", command=self.export_rules_xlsx)
        self.btn_rules.pack(side="left", padx=(int(8 * s), 0))
        self.btn_excel = ttk.Button(bottom, text="导出 Excel", command=self.export_xlsx)
        self.btn_csv = ttk.Button(bottom, text="导出 CSV", command=self.export_csv)
        self.btn_json = ttk.Button(bottom, text="导出 JSON", command=self.export_json)
        self.btn_copy = ttk.Button(bottom, text="复制表格  Ctrl+C", command=self.copy_table)
        self.btn_open = ttk.Button(bottom, text="打开发票 PDF", command=self.open_selected)
        for b in (self.btn_excel, self.btn_csv, self.btn_json, self.btn_copy, self.btn_open):
            b.pack(side="right", padx=(int(6 * s), 0))
            b.state(["disabled"])

        # ★ pack 顺序：先给底部固定条留位置，最后再让表格区占用剩余空间，
        #   否则 notebook 会把底部按钮挤出窗口（实测过）。
        bottom.pack(side="bottom", fill="x", padx=int(14 * s), pady=(0, int(8 * s)))
        status.pack(side="bottom", fill="x")
        stats.pack(side="bottom", fill="x", padx=int(14 * s), pady=(0, int(6 * s)))
        self.notebook.pack(fill="both", expand=True, padx=int(14 * s),
                           pady=(int(6 * s), int(6 * s)))

        self._build_menu()

        if _HAS_DND:
            self._register_drop(root)

        root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _make_tree(self, parent, defs, which):
        frame = tk.Frame(parent, bg=CARD)
        frame.pack(fill="both", expand=True)
        cols = [d[0] for d in defs]
        tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="extended")
        last = defs[-1][0] if defs else None
        for key, title, width, anchor, _numeric in defs:
            tree.heading(key, text=title, anchor=anchor)
            tree.column(key, width=int(width * self.s), minwidth=int(40 * self.s),
                        anchor=anchor, stretch=(key == last or key == "goods"))
        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tree.tag_configure("even", background="#ffffff")
        tree.tag_configure("odd", background="#f7f9fc")
        tree.tag_configure("warn", background=WARN_BG)
        tree.tag_configure("dup", background=DUP_BG)
        tree.tag_configure("locked", background="#fff4e5")
        tree.tag_configure("noreimb", background="#fff0f0")
        tree.tag_configure("unchecked", foreground="#98a2b3")
        tree.bind("<Double-1>", lambda e: self.open_selected())
        tree.bind("<Button-3>", self._tree_menu)
        for key, _t, _w, _a, _n in defs:
            tree.heading(key, command=lambda k=key, w=which: self._sort_by(w, k))
        if _HAS_DND:
            self._register_drop(tree)
        return tree

    def _register_drop(self, widget):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
        except Exception:                           # noqa: BLE001
            pass

    def _build_menu(self):
        menubar = tk.Menu(self.root, font=(FONT, 9))
        m_file = tk.Menu(menubar, tearoff=0, font=(FONT, 9))
        m_file.add_command(label="选择发票 PDF…", accelerator="Ctrl+O", command=self.pick_files)
        m_file.add_command(label="选择文件夹…", accelerator="Ctrl+Shift+O", command=self.pick_folder)
        m_file.add_separator()
        m_file.add_command(label="生成入库单 Word…", accelerator="Ctrl+W", command=self.export_word)
        m_file.add_separator()
        m_file.add_command(label="导出 Excel…", accelerator="Ctrl+E", command=self.export_xlsx)
        m_file.add_command(label="导出 CSV…", command=self.export_csv)
        m_file.add_command(label="导出 JSON…", command=self.export_json)
        m_file.add_command(label="导出 四类合并 发票 PDF…", accelerator="Ctrl+P", command=self.export_pdf)
        m_file.add_command(label="导出 500以上 发票 PDF…", command=self.export_pdf_500)
        m_file.add_command(label="导出分类规则 xlsx…", command=self.export_rules_xlsx)
        m_file.add_separator()
        m_file.add_command(label="退出", command=self.on_close)
        menubar.add_cascade(label="文件", menu=m_file)

        m_tool = tk.Menu(menubar, tearoff=0, font=(FONT, 9))
        m_tool.add_command(label="编辑分类规则.json", command=self.edit_rules)
        m_tool.add_command(label="打开配置目录", command=lambda: open_path(config_dir()))
        m_tool.add_command(label="重新载入分类规则", command=self.reload_rules)
        menubar.add_cascade(label="工具", menu=m_tool)

        m_help = tk.Menu(menubar, tearoff=0, font=(FONT, 9))
        m_help.add_command(label="使用说明", command=self.show_help)
        m_help.add_command(label="提取算法说明", command=self.show_algorithm)
        m_help.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=m_help)
        self.root.configure(menu=menubar)

    def _bind_keys(self):
        r = self.root
        r.bind("<Control-o>", lambda e: self.pick_files())
        r.bind("<Control-O>", lambda e: self.pick_files())
        r.bind("<Control-Shift-O>", lambda e: self.pick_folder())
        r.bind("<Control-e>", lambda e: self.export_xlsx())
        r.bind("<Control-E>", lambda e: self.export_xlsx())
        r.bind("<Control-w>", lambda e: self.export_word())
        r.bind("<Control-W>", lambda e: self.export_word())
        r.bind("<Control-p>", lambda e: self.export_pdf())
        r.bind("<Control-P>", lambda e: self.export_pdf())
        r.bind("<F5>", lambda e: self.start())
        r.bind("<Control-c>", self._on_ctrl_c)
        r.bind("<Control-C>", self._on_ctrl_c)
        r.bind("<Escape>", lambda e: self.stop())

    def _on_ctrl_c(self, event):
        # 表格里 Ctrl+C 复制表格；日志里保留系统默认复制
        if self.notebook.index("current") == 2:
            return None
        self.copy_table()
        return "break"

    def _tree_menu(self, event):
        tree = event.widget
        iid = tree.identify_row(event.y)
        if iid:
            if iid not in tree.selection():
                tree.selection_set(iid)
        m = tk.Menu(self.root, tearoff=0, font=(FONT, 9))
        if tree is self.tree_sum:
            m.add_command(label="勾选 / 取消勾选所选", command=self._toggle_selected_summary)
            m.add_separator()
        m.add_command(label="复制所选/全部", command=self.copy_table)
        m.add_command(label="打开发票 PDF", command=self.open_selected)
        m.add_command(label="打开 PDF 所在文件夹", command=self.open_folder_of_selected)
        m.add_separator()
        m.add_command(label="导出 Excel…", command=self.export_xlsx)
        m.add_command(label="导出 CSV…", command=self.export_csv)
        try:
            m.tk_popup(event.x_root, event.y_root)
        finally:
            m.grab_release()

    # ------------------------------------------------------------------
    # 文件选择 / 拖放
    # ------------------------------------------------------------------
    def _on_drop(self, event):
        try:
            paths = list(self.root.tk.splitlist(event.data))
        except Exception:                           # noqa: BLE001
            paths = [event.data]
        self.add_paths(paths, autostart=True)

    def pick_files(self):
        fs = filedialog.askopenfilenames(
            title="选择 PDF 发票（可 Ctrl / Shift 多选）",
            filetypes=[("PDF 发票", "*.pdf"), ("所有文件", "*.*")])
        if fs:
            self.add_paths(fs, autostart=True)

    def pick_folder(self):
        d = filedialog.askdirectory(title="选择放有 PDF 发票的文件夹（只扫本层）")
        if not d:
            return
        self.add_paths([d], autostart=True)

    def add_paths(self, paths, autostart=True):
        added = 0
        for p in paths:
            p = os.path.abspath(str(p))
            if os.path.isdir(p):
                fs, subs = scan_folder(p)
                if not fs:
                    self._log("[!] 文件夹里没有 PDF：%s" % p, "warn")
                for s in subs:
                    self._log("    忽略子文件夹 %s/（不递归，避免重复报销）" % s)
                for f in fs:
                    if f not in self.files:
                        self.files.append(f)
                        added += 1
            elif p.lower().endswith(".pdf") and os.path.isfile(p):
                if p not in self.files:
                    self.files.append(p)
                    added += 1
        self.files.sort(key=lambda x: (os.path.basename(x).lower(), x))
        self._update_count()
        if added:
            self._log("已加入 %d 个 PDF（共 %d 个）" % (added, len(self.files)))
        elif not self.files:
            self._log("[!] 没有可用的 PDF", "warn")
        if added and autostart:
            self.start()

    def clear_all(self):
        if self.busy:
            return
        self.files = []
        self.raw_invoices = []
        self.invoices = []
        self.detail_rows = []
        self.dup_numbers = set()
        self.skipped_files = []
        self.date_var.set("")
        self.dedup_var.set(True)
        self.filter_info_var.set("")
        self._render()
        self._update_count()
        self._enable_actions(False)
        self._log("已清空")
        self._set_status("还没有发票 —— 拖入 PDF，或点左上角「选择发票 PDF…」")

    # ------------------------------------------------------------------
    # 自动去重 / 开票日期（起始日至今）筛选
    # ------------------------------------------------------------------
    def _parse_start_date(self, quiet: bool = False):
        s = self.date_var.get().strip()
        if not s:
            return None, True
        d = core.parse_date_value(s)
        if d is None:
            if not quiet:
                messagebox.showwarning(
                    APP_TITLE,
                    "开票日期格式不对：%s\n\n请填 YYYY-MM-DD，例如 2026-01-01；留空表示全部。" % s)
            return None, False
        return d, True

    def _lock_hits(self, inv) -> list:
        """发票中命中「无法报销」规则的关键词。"""
        hits = []
        if not self.classify:
            return hits
        for it in inv.get("items") or []:
            rm, kw = self.classify(it.get("name") or "")
            if rm == core.NON_REIMBURSABLE_REMARK:
                k = kw or core.keyword_from_name(it.get("name"))
                if k and k not in hits:
                    hits.append(k)
        return hits

    def _apply_filters(self, log: bool = True):
        """按「自动去重」+「开票日期从起始日至今」重新生成 self.invoices。"""
        if not self.raw_invoices:
            self.invoices = []
            self.filter_info_var.set("")
            return 0, 0
        raw = list(self.raw_invoices)
        start, ok = self._parse_start_date()
        if not ok:
            return 0, 0
        removed_date = 0
        if start is not None:
            raw, removed = core.filter_invoices_by_date(
                raw, start, datetime.date.today())
            removed_date = len(removed)
        removed_dup = 0
        if self.dedup_var.get():
            raw, removed = core.dedup_invoices(raw)
            removed_dup = len(removed)
        for inv in raw:
            hits = self._lock_hits(inv)
            inv["_locked"] = bool(hits)
            inv["_lock_keywords"] = hits
            inv["_checked"] = not hits
        self.invoices = raw
        self.dup_numbers = (set() if self.dedup_var.get()
                            else set(core.find_duplicates(raw).keys()))
        self.detail_rows = []
        self._clear_tables()
        self._render()
        self._update_count()
        self._enable_actions(bool(self.invoices))

        parts = []
        if self.dedup_var.get():
            parts.append("去重 -%d" % removed_dup)
        if start is not None:
            parts.append("%s 至今 -%d" % (start.isoformat(), removed_date))
        parts.append("剩余 %d 张" % len(self.invoices))
        info = " · ".join(parts)
        self.filter_info_var.set(info)
        if log:
            self._log("筛选：" + info)
        s = core.summarize(self._checked_invoices())
        if self.invoices:
            self._set_status("筛选后 %d 张：%d 条明细，价税合计 ¥%s" % (
                len(self.invoices), s["items"], core.fmt_money(s["total"])))
        else:
            self._set_status("筛选后没有发票 —— 检查开票日期或去重条件")
        return removed_dup, removed_date

    def apply_date_filter(self):
        if not self.raw_invoices:
            self._set_status("还没有发票 —— 先选择 PDF 提取")
            return
        start, ok = self._parse_start_date()
        if not ok:
            return
        self._apply_filters()

    def clear_date_filter(self):
        self.date_var.set("")
        if self.raw_invoices:
            self._apply_filters()

    def reapply_filters(self):
        if self.raw_invoices:
            self._apply_filters()

    def record_unchecked(self):
        """把当前未勾选发票的商品词记录为「无法报销」，下次自动不勾选。"""
        if not self.invoices:
            messagebox.showinfo(APP_TITLE, "还没有发票。")
            return
        unchecked = [inv for inv in self.invoices
                     if not inv.get("_checked", True) and not inv.get("_locked")]
        if not unchecked:
            messagebox.showinfo(APP_TITLE, "当前没有被手动取消勾选的发票。\n\n"
                                           "已被规则锁定/自动不勾选的发票不用重复记录。")
            return
        proposals = []
        for inv in unchecked:
            for it in inv.get("items") or []:
                kw = core.keyword_from_name(it.get("name"))
                if kw and kw not in proposals:
                    proposals.append(kw)
        if not proposals:
            messagebox.showinfo(APP_TITLE, "未勾选的发票没有可记录的商品名称。")
            return

        s = self.s
        win = tk.Toplevel(self.root)
        win.title("记录未勾选发票为无法报销")
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("%dx%d" % (int(760 * s), int(560 * s)))
        win.minsize(int(640 * s), int(440 * s))
        win.grab_set()

        body = tk.Frame(win, bg=BG)
        body.pack(fill="both", expand=True, padx=int(18 * s), pady=int(14 * s))
        tk.Label(body, text="当前有 %d 张未勾选发票" % len(unchecked),
                 bg=BG, fg=INK, font=(FONT, 12, "bold")).pack(anchor="w")
        tk.Label(body, text="下面是从这些发票商品名生成的建议关键词（每行一个，可以修改/删除）。\n"
                           "记录后，命中这些关键词的发票下次会自动不勾选（锁定）；要勾选会弹警告。",
                 bg=BG, fg=MUTED, font=(FONT, 9), justify="left").pack(
            anchor="w", pady=(int(4 * s), int(8 * s)))

        box = tk.Frame(body, bg=CARD, highlightbackground=LINE, highlightthickness=1)
        box.pack(fill="both", expand=True)
        txt = tk.Text(box, height=12, wrap="none", font=(FONT, 10),
                      bg=CARD, fg=INK, undo=True)
        sb = ttk.Scrollbar(box, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        txt.insert("1.0", "\n".join(proposals))

        tk.Label(body, text="分类规则文件：%s（无法报销规则）" % os.path.join(config_dir(), core.CLASSIFY_FILE),
                 bg=BG, fg=MUTED, font=(FONT, 8), anchor="w").pack(
            fill="x", pady=(int(6 * s), 0))

        btns = tk.Frame(win, bg=BG)
        btns.pack(fill="x", padx=int(18 * s), pady=(0, int(14 * s)))
        ttk.Button(btns, text="取消", command=win.destroy).pack(
            side="right", padx=(int(6 * s), 0))
        save_btn = ttk.Button(btns, text="保存记录", style="Primary.TButton")
        save_btn.pack(side="right")

        def do_save():
            kws = []
            seen = set()
            for line in txt.get("1.0", "end").splitlines():
                k = line.strip()
                if k and k.lower() not in seen:
                    seen.add(k.lower())
                    kws.append(k)
            if not kws:
                messagebox.showinfo(APP_TITLE, "至少保留一个关键词。", parent=win)
                return
            rules = self.rules
            rlist = rules.setdefault("规则", [])
            rule = next((r for r in rlist
                         if str(r.get("备注") or "").strip() == core.NON_REIMBURSABLE_REMARK), None)
            if rule is None:
                rule = {"备注": core.NON_REIMBURSABLE_REMARK,
                        "说明": "私人用品/个人消费，不能报销；由「记录未勾选」持续追加",
                        "关键词": [], "记录": []}
                rlist.insert(0, rule)
            old_kws = [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]
            merged = []
            for k in old_kws + kws:
                if k.lower() not in {x.lower() for x in merged}:
                    merged.append(k)
            rule["关键词"] = merged
            records = rule.setdefault("记录", [])
            existing_rec = {(str(r.get("关键词") or "").lower(),
                             str(r.get("发票号码") or ""),
                             str(r.get("品名") or "")) for r in records}
            now = time.strftime("%Y-%m-%d %H:%M:%S")
            for kw in kws:
                sources = []
                for inv in unchecked:
                    for it in inv.get("items") or []:
                        if kw.lower() in core.keyword_from_name(it.get("name")).lower():
                            sources.append((inv.get("invoice_no") or "", it.get("name") or ""))
                if not sources:
                    sources = [(inv.get("invoice_no") or "", "") for inv in unchecked]
                for no, name in sources[:50]:
                    key = (kw.lower(), str(no), str(name))
                    if key in existing_rec:
                        continue
                    existing_rec.add(key)
                    records.append({"关键词": kw, "发票号码": no,
                                    "品名": name, "时间": now})
            try:
                rpath = core.save_classify_rules(config_dir(), rules)
            except Exception as e:                  # noqa: BLE001
                self._log("[×] 保存分类规则失败：%s" % e, "err")
                messagebox.showerror(APP_TITLE, "保存失败：\n%s" % e, parent=win)
                return
            self.rules = rules
            self.classify = core.make_classifier(rules)
            self.classify_path = rpath
            for inv in self.invoices:
                hits = self._lock_hits(inv)
                inv["_locked"] = bool(hits)
                inv["_lock_keywords"] = hits
                if hits:
                    inv["_checked"] = False
            win.destroy()
            self._render_summary()
            self._refresh_derived()
            self._log("已向「无法报销」规则追加 %d 个关键词；命中发票已锁定/不勾选 → %s" % (
                len(kws), rpath), "ok")
            self._set_status("已把 %d 个关键词追加进无法报销规则；锁定发票需确认才能勾选" % len(kws))
            xlsx_err = None
            try:
                rules_export.export_rules_xlsx(rules, self.rules_xlsx, rpath)
            except Exception as e:                  # noqa: BLE001
                xlsx_err = e
                self._log("[!] 分类规则 xlsx 更新失败：%s" % e, "warn")
            if xlsx_err is not None:
                messagebox.showwarning(
                    APP_TITLE,
                    "关键词已写入分类规则，并已锁定发票；但规则表 xlsx 更新失败"
                    "（可能正被 Excel 打开）：\n%s" % xlsx_err)
            elif messagebox.askyesno(
                    APP_TITLE,
                    "已把 %d 个关键词追加进「无法报销」规则。\n\n规则文件：\n%s\n\n"
                    "规则表：\n%s\n\n现在打开规则表吗？"
                    % (len(kws), rpath, self.rules_xlsx)):
                open_path(self.rules_xlsx)

        save_btn.configure(command=do_save)
        win.bind("<Escape>", lambda _e: win.destroy())
        win.bind("<Control-Return>", lambda _e: do_save())
        win.update_idletasks()
        try:
            px, py = self.root.winfo_rootx(), self.root.winfo_rooty()
            pw, ph = self.root.winfo_width(), self.root.winfo_height()
            ww, wh = win.winfo_width(), win.winfo_height()
            win.geometry("+%d+%d" % (px + max(0, (pw - ww) // 2), py + max(0, (ph - wh) // 2)))
        except Exception:                           # noqa: BLE001
            pass

    # ------------------------------------------------------------------
    # 右键：把商品直接列入「无法报销」并锁定
    # ------------------------------------------------------------------
    @staticmethod
    def _menu_text(text, limit=42):
        s = " ".join(str(text or "").split())
        return s if len(s) <= limit else s[:limit - 1] + "…"

    def _popup_menu(self, menu, event):
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            try:
                menu.grab_release()
            except Exception:                       # noqa: BLE001
                pass

    def _copy_text(self, text):
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(str(text or ""))
            self._set_status("已复制：%s" % self._menu_text(text, 60))
        except Exception as e:                      # noqa: BLE001
            self._log("[!] 复制失败：%s" % e, "warn")

    def _on_detail_context(self, event):
        tree = self.tree_detail
        iid = tree.identify_row(event.y)
        if not iid:
            return
        tree.selection_set(iid)
        tree.focus(iid)
        row = self._row_by_iid.get(iid)
        if not row:
            return
        name = row.get("name") or ""
        kw = core.keyword_from_name(name) or name.strip()
        invoice_no = row.get("invoice_no") or ""
        menu = tk.Menu(self.root, tearoff=0, font=(FONT, 9))
        menu.add_command(
            label="列入无法报销并锁定：%s" % self._menu_text(kw),
            command=lambda k=kw, n=invoice_no, p=name:
                self._append_nr_keyword(k, n, p, "右键-明细"))
        self._add_delete_submenu(menu, [name])
        menu.add_command(
            label="自定义关键词…",
            command=lambda k=kw, n=invoice_no, p=name:
                self._custom_nr_keyword(k, n, p))
        menu.add_separator()
        menu.add_command(label="复制品名", command=lambda p=name: self._copy_text(p))
        self._popup_menu(menu, event)

    def _on_summary_context(self, event):
        tree = self.tree_sum
        iid = tree.identify_row(event.y)
        if not iid:
            return
        tree.selection_set(iid)
        tree.focus(iid)
        inv = self._inv_by_iid.get(iid)
        if not inv:
            return
        items = inv.get("items") or []
        invoice_no = inv.get("invoice_no") or ""
        menu = tk.Menu(self.root, tearoff=0, font=(FONT, 9))
        if not items:
            menu.add_command(label="该发票没有商品明细", state="disabled")
        elif len(items) == 1:
            it = items[0]
            name = it.get("name") or ""
            kw = core.keyword_from_name(name) or name.strip()
            menu.add_command(
                label="列入无法报销并锁定：%s" % self._menu_text(kw),
                command=lambda k=kw, n=invoice_no, p=name:
                    self._append_nr_keyword(k, n, p, "右键-汇总"))
        else:
            sub = tk.Menu(menu, tearoff=0, font=(FONT, 9))
            for it in items[:30]:
                name = it.get("name") or ""
                kw = core.keyword_from_name(name) or name.strip()
                sub.add_command(
                    label=self._menu_text(kw),
                    command=lambda k=kw, n=invoice_no, p=name:
                        self._append_nr_keyword(k, n, p, "右键-汇总"))
            menu.add_cascade(label="选择商品列入无法报销", menu=sub)
        menu.add_separator()
        self._add_delete_submenu(
            menu, [it.get("name") or "" for it in items])
        default_kw = ""
        if items:
            name0 = items[0].get("name") or ""
            default_kw = core.keyword_from_name(name0) or name0.strip()
        menu.add_command(
            label="自定义关键词…",
            command=lambda k=default_kw, n=invoice_no:
                self._custom_nr_keyword(k, n, ""))
        self._popup_menu(menu, event)

    def _custom_nr_keyword(self, default_kw, invoice_no, product):
        kw = simpledialog.askstring(
            "无法报销关键词",
            "输入关键词（商品品名包含它就锁定）：",
            initialvalue=default_kw, parent=self.root)
        if kw is not None:
            self._append_nr_keyword(kw, invoice_no, product, "右键-自定义")

    def _append_nr_keyword(self, keyword, invoice_no="", product="", source="右键"):
        """把关键词追加进「无法报销」规则，并立即锁定命中发票。"""
        kw = " ".join(str(keyword or "").split())
        if not kw:
            self._set_status("关键词为空，未添加")
            return
        rules = self.rules
        rlist = rules.setdefault("规则", [])
        rule = next((r for r in rlist
                     if str(r.get("备注") or "").strip() == core.NON_REIMBURSABLE_REMARK), None)
        if rule is None:
            rule = {"备注": core.NON_REIMBURSABLE_REMARK,
                    "说明": "私人用品/个人消费，不能报销；右键可随时追加关键词",
                    "关键词": [], "记录": []}
            rlist.insert(0, rule)
        kws = [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]
        exists = any(k.lower() == kw.lower() for k in kws)
        if not exists:
            kws.append(kw)
        rule["关键词"] = kws
        records = rule.setdefault("记录", [])
        rec_key = (kw.lower(), str(invoice_no or ""), str(product or ""))
        record_exists = any(
            (str(r.get("关键词") or "").lower(),
             str(r.get("发票号码") or ""),
             str(r.get("品名") or "")) == rec_key for r in records)
        if not record_exists:
            records.append({
                "关键词": kw,
                "发票号码": str(invoice_no or ""),
                "品名": str(product or ""),
                "时间": time.strftime("%Y-%m-%d %H:%M:%S"),
                "来源": source,
            })
        try:
            rpath = core.save_classify_rules(config_dir(), rules)
        except Exception as e:                      # noqa: BLE001
            self._log("[×] 保存分类规则失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "保存「无法报销」关键词失败：\n%s" % e,
                                 parent=self.root)
            return
        self.rules = rules
        self.classify = core.make_classifier(rules)
        self.classify_path = rpath
        for inv in self.invoices:
            hits = self._lock_hits(inv)
            inv["_locked"] = bool(hits)
            inv["_lock_keywords"] = hits
            if hits:
                inv["_checked"] = False
        self._render_summary()
        self._refresh_derived()
        self._log("已%s「无法报销」关键词：%s（%s）" % (
            "更新" if exists else "加入", kw, rpath), "ok")
        self._set_status("已加入无法报销关键词「%s」；命中发票自动锁定/不勾选" % kw)
        try:
            rules_export.export_rules_xlsx(rules, self.rules_xlsx, rpath)
        except Exception as e:                      # noqa: BLE001
            self._log("[!] 分类规则 xlsx 更新失败：%s" % e, "warn")
            messagebox.showwarning(
                APP_TITLE,
                "关键词已写入分类规则并锁定；但规则表 xlsx 更新失败（可能正被 Excel 打开）：\n%s" % e,
                parent=self.root)

    def _nr_keywords(self):
        rule = next((r for r in self.rules.get("规则", [])
                     if str(r.get("备注") or "").strip() == core.NON_REIMBURSABLE_REMARK), None)
        if not rule:
            return []
        return [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]

    def _nr_matching_keywords(self, name):
        s = str(name or "").lower()
        if not s:
            return []
        return [k for k in self._nr_keywords() if k.lower() in s]

    def _add_delete_submenu(self, menu, names):
        matched = []
        for name in names:
            for k in self._nr_matching_keywords(name):
                if k not in matched:
                    matched.append(k)
        sub = tk.Menu(menu, tearoff=0, font=(FONT, 9))
        if not matched:
            sub.add_command(label="当前商品未命中无法报销关键词", state="disabled")
        else:
            for k in matched:
                sub.add_command(
                    label="删除：%s" % self._menu_text(k),
                    command=lambda key=k: self._remove_nr_keyword(key))
        menu.add_cascade(label="删除无法报销关键词", menu=sub)

    def _remove_nr_keyword(self, keyword):
        """从「无法报销」规则删除关键词，立即重新分类并更新规则表 xlsx。"""
        kw = " ".join(str(keyword or "").split())
        if not kw:
            return
        rule = next((r for r in self.rules.get("规则", [])
                     if str(r.get("备注") or "").strip() == core.NON_REIMBURSABLE_REMARK), None)
        if rule is None:
            self._set_status("规则中没有「无法报销」条目")
            return
        kws = [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]
        remaining = [k for k in kws if k.lower() != kw.lower()]
        if len(remaining) == len(kws):
            self._set_status("规则中没有关键词「%s」" % kw)
            return
        if not messagebox.askyesno(
                "删除无法报销关键词",
                "确定从「无法报销」规则删除「%s」吗？\n\n"
                "删除后会立即重新分类，并自动更新规则表 xlsx；"
                "不再被其他关键词命中的发票会自动恢复勾选。" % kw,
                parent=self.root):
            return
        rule["关键词"] = remaining
        records = rule.get("记录") or []
        rule["记录"] = [r for r in records
                        if str(r.get("关键词") or "").lower() != kw.lower()]
        try:
            rpath = core.save_classify_rules(config_dir(), self.rules)
        except Exception as e:                      # noqa: BLE001
            self._log("[×] 保存分类规则失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "删除「无法报销」关键词失败：\n%s" % e,
                                 parent=self.root)
            return
        self.classify = core.make_classifier(self.rules)
        self.classify_path = rpath
        for inv in self.invoices:
            was_locked = bool(inv.get("_locked"))
            hits = self._lock_hits(inv)
            inv["_locked"] = bool(hits)
            inv["_lock_keywords"] = hits
            if hits:
                inv["_checked"] = False
            elif was_locked:
                inv["_checked"] = True
        self._render_summary()
        self._refresh_derived()
        self._log("已从「无法报销」规则删除关键词：%s（%s）" % (kw, rpath), "ok")
        self._set_status("已删除无法报销关键词「%s」；规则表和分类已自动更新" % kw)
        try:
            rules_export.export_rules_xlsx(self.rules, self.rules_xlsx, rpath)
        except Exception as e:                      # noqa: BLE001
            self._log("[!] 分类规则 xlsx 更新失败：%s" % e, "warn")
            messagebox.showwarning(
                APP_TITLE,
                "关键词已删除并重新分类；但规则表 xlsx 更新失败（可能正被 Excel 打开）：\n%s" % e,
                parent=self.root)

    def _update_count(self):
        if not self.files:
            self.count_var.set("未选择 PDF")
            return
        txt = "已选 %d 个 PDF" % len(self.files)
        if self.invoices:
            if len(self.invoices) < len(self.raw_invoices):
                txt += " · 有效 %d 张" % len(self.invoices)
            txt += " · 已勾选 %d/%d 张" % (len(self._checked_invoices()), len(self.invoices))
        elif self.raw_invoices:
            txt += " · 筛选后 0 张"
        if self.skipped_files:
            txt += " · 未识别 %d 个" % len(self.skipped_files)
        self.count_var.set(txt)

    # ------------------------------------------------------------------
    # 勾选：只有勾选的发票参与合计 / 明细 / 导出 / 入库单
    # ------------------------------------------------------------------
    def _checked_invoices(self) -> list:
        return [inv for inv in self.invoices if inv.get("_checked", True)]

    def set_all_checked(self, value):
        """value=True 全选 / False 全不选 / None 反选。"""
        if not self.invoices:
            return
        locked_to_check = []
        for inv in self.invoices:
            target = (not bool(inv.get("_checked", True))) if value is None else bool(value)
            if target and inv.get("_locked") and not inv.get("_checked", True):
                locked_to_check.append(inv)
        allow_locked = True
        if locked_to_check:
            allow_locked = messagebox.askyesno(
                "无法报销锁定",
                "有 %d 张发票被记录为「无法报销」，默认不勾选。\n\n"
                "仍要全部勾选吗？" % len(locked_to_check),
                parent=self.root)
        for inv in self.invoices:
            target = (not bool(inv.get("_checked", True))) if value is None else bool(value)
            if target and inv.get("_locked") and not allow_locked:
                continue
            inv["_checked"] = target
            if target and inv.get("_locked"):
                inv["_lock_override"] = True
        self._render_summary()
        self._refresh_derived()

    def _confirm_locked_check(self, inv) -> bool:
        kws = inv.get("_lock_keywords") or []
        msg = "该发票已被记录为「无法报销」，默认不勾选。"
        if kws:
            msg += "\n\n命中关键词：%s" % "、".join(kws[:10])
        msg += "\n\n仍要勾选吗？"
        return messagebox.askyesno("无法报销锁定", msg, parent=self.root)

    def _on_sum_click(self, event):
        tree = self.tree_sum
        if tree.identify_column(event.x) != "#1":
            return
        iid = tree.identify_row(event.y)
        if not iid:
            return
        now = time.time()
        # 双击会连续来两次 Button-1：只认第一次，避免“点两下等于没点”
        if (iid == getattr(self, "_last_pick_iid", None)
                and now - getattr(self, "_last_pick_t", 0.0) < 0.35):
            self._last_pick_t = 0.0
            return "break"
        self._last_pick_iid = iid
        self._last_pick_t = now
        self._toggle_invoice(iid)
        return "break"

    def _on_tree_double(self, event):
        tree = event.widget
        if tree is self.tree_sum and tree.identify_column(event.x) == "#1":
            return "break"
        self.open_selected()

    def _toggle_invoice(self, iid):
        inv = self._inv_by_iid.get(iid)
        if inv is None:
            return
        target = not bool(inv.get("_checked", True))
        if target and inv.get("_locked") and not self._confirm_locked_check(inv):
            return
        inv["_checked"] = target
        if target and inv.get("_locked"):
            inv["_lock_override"] = True
        self.tree_sum.set(iid, "pick", "☑" if inv["_checked"] else "☐")
        self.tree_sum.set(iid, "lock",
                          ("已勾选" if inv["_checked"] else "锁定")
                          if inv.get("_locked") else "")
        try:
            n = self.tree_sum.index(iid) + 1
        except Exception:                           # noqa: BLE001
            n = 0
        self.tree_sum.item(iid, tags=tuple(self._summary_tags(inv, n)))
        self._refresh_derived()

    def _toggle_selected_summary(self):
        sel = self.tree_sum.selection()
        if not sel:
            return
        locked_to_check = []
        for iid in sel:
            inv = self._inv_by_iid.get(iid)
            if (inv is not None and not inv.get("_checked", True)
                    and inv.get("_locked")):
                locked_to_check.append(inv)
        allow_locked = True
        if locked_to_check:
            allow_locked = messagebox.askyesno(
                "无法报销锁定",
                "选中的发票里有 %d 张被记录为「无法报销」。\n\n仍要勾选吗？"
                % len(locked_to_check), parent=self.root)
        for iid in sel:
            inv = self._inv_by_iid.get(iid)
            if inv is None:
                continue
            target = not bool(inv.get("_checked", True))
            if target and inv.get("_locked") and not allow_locked:
                continue
            inv["_checked"] = target
            if target and inv.get("_locked"):
                inv["_lock_override"] = True
        self._render_summary()
        self._refresh_derived()

    def _summary_tags(self, inv, n):
        tags = ["even" if n % 2 == 0 else "odd"]
        if inv.get("_locked"):
            tags.append("locked")
        no = inv.get("invoice_no") or ""
        if no and no in self.dup_numbers:
            tags.append("dup")
        elif inv.get("warnings"):
            tags.append("warn")
        if not inv.get("_checked", True):
            tags.append("unchecked")
        return tags

    def _group_totals(self):
        """四类统计与入库单同口径：一张发票只归入金额最大的类别。"""
        lat_mat = lat_test = long_mat = long_test = 0
        nr = uncat = entity = 0
        unique, _ = core.dedup_invoices(self._checked_invoices())
        rows, _warns = word_export.build_invoice_category_rows(unique, self.classify)
        for r in rows:
            rm = r.get("remark") or ""
            sub = int(r.get("_subtotal_c") or 0)
            if rm == "横向专用材料费":
                lat_mat += sub
            elif rm == "横向测试加工费":
                lat_test += sub
            elif rm == "纵向专用材料费":
                long_mat += sub
            elif rm == "纵向测试加工费":
                long_test += sub
            else:
                lat_mat += sub
        for r in self.detail_rows:
            rm = r.get("remark") or ""
            sub = int(r.get("subtotal") or 0)
            if rm == core.NON_REIMBURSABLE_REMARK:
                nr += sub
            elif rm == core.ENTITY_MATERIAL_REMARK:
                entity += sub
        return lat_mat, lat_test, long_mat, long_test, nr, uncat, entity

    def _update_stats(self, checked):
        s = core.summarize(checked)
        lat_mat, lat_test, long_mat, long_test, nr, uncat, entity = self._group_totals()
        total = lat_mat + lat_test + long_mat + long_test + uncat
        included = [r for r in self.detail_rows
                    if r.get("remark") != core.NON_REIMBURSABLE_REMARK]
        base = sum(int(r.get("amount") or 0) for r in included)
        tax = sum(int(r.get("tax") or 0) for r in included)
        self.pick_var.set("已勾选 %d/%d 张" % (len(checked), len(self.invoices)))
        self.stat_count.set("发票 %d/%d 张 · 明细 %d 条"
                            % (len(checked), len(self.invoices), len(self.detail_rows)))
        self.stat_total.set("总费用（可报销） ¥%s" % core.fmt_money(total))
        self.stat_material.set("材料合计（进材料入库单） ¥%s" % core.fmt_money(
            lat_mat + long_mat))
        self.stat_lat_groups.set(
            "横向专用材料费 ¥%s　横向测试加工费 ¥%s"
            % (core.fmt_money(lat_mat), core.fmt_money(lat_test)))
        self.stat_long_groups.set(
            "纵向专用材料费 ¥%s　纵向测试加工费 ¥%s"
            % (core.fmt_money(long_mat), core.fmt_money(long_test)))
        self.stat_split.set("不含税 ¥%s　税额 ¥%s" % (
            core.fmt_money(base), core.fmt_money(tax)))
        notes = []
        if self.skipped_files:
            notes.append("未识别 %d 个文件" % len(self.skipped_files))
        dups = core.find_duplicates(checked)
        if dups:
            notes.append("重复发票 %d 张" % sum(len(v) for v in dups.values()))
        locked = sum(1 for inv in self.invoices if inv.get("_locked"))
        if locked:
            notes.append("锁定 %d 张" % locked)
        unique, _ = core.dedup_invoices(self._checked_invoices())
        mixed = sum(1 for inv in unique
                    if len(word_export.invoice_group_indexes(inv, self.classify)) > 1)
        if mixed:
            notes.append("跨类发票 %d 张整票归类" % mixed)
        self.stat_notes.set("　".join(notes))
        extra = []
        if nr:
            extra.append("无法报销 ¥%s" % core.fmt_money(nr))
        if entity:
            extra.append("其中实体材料 ¥%s（已计入横向材料费）" % core.fmt_money(entity))
        if lat_test or long_test:
            extra.append("测试加工费单独生成测试加工入库单")
        self.stat_extra.set("　".join(extra) if extra else ("全部已分类" if checked else ""))
        return s

    def _refresh_derived(self):
        """勾选变化后，只重算依赖“已勾选发票”的东西。"""
        checked = self._checked_invoices()
        self.detail_rows = core.flatten_rows(checked, classify=self.classify)
        self._render_detail()
        s = self._update_stats(checked)
        self._update_count()
        self._enable_actions(bool(checked))
        lat_mat, lat_test, long_mat, long_test, nr, uncat, entity = self._group_totals()
        if checked:
            self._set_status(
                "已勾选 %d/%d 张：横向材料 ¥%s / 横向测试 ¥%s / 纵向材料 ¥%s / 纵向测试 ¥%s"
                % (len(checked), len(self.invoices), core.fmt_money(lat_mat),
                   core.fmt_money(lat_test), core.fmt_money(long_mat),
                   core.fmt_money(long_test)))
        else:
            self._set_status("已勾选 0 张 —— 至少勾选一张发票才能导出 / 生成入库单")

    def _need_checked(self):
        if not self._need_data():
            return None
        invs = self._checked_invoices()
        if not invs:
            messagebox.showinfo(APP_TITLE, "请先在「发票汇总」里勾选至少一张发票。")
            return None
        return invs

    # ------------------------------------------------------------------
    # 提取
    # ------------------------------------------------------------------
    def start(self):
        if self.busy:
            return
        if not self.files:
            messagebox.showwarning(APP_TITLE, "请先选择 PDF 发票（或直接把 PDF 拖进窗口）")
            return
        self.busy = True
        self.stop_flag = False
        self.btn_run.state(["disabled"])
        self.btn_stop.state(["!disabled"])
        self.progress.configure(mode="determinate", maximum=100, value=0)
        self._set_status("正在提取…")
        self.raw_invoices = []
        self.invoices = []
        self.detail_rows = []
        self.dup_numbers = set()
        self.skipped_files = []
        self.filter_info_var.set("")
        self._clear_tables()
        self._render()
        self._enable_actions(False)
        self._log("=" * 74)
        self._log("开始提取 %d 个 PDF（%s）" % (len(self.files), time.strftime("%H:%M:%S")))
        threading.Thread(target=self._worker, daemon=True).start()

    def stop(self):
        if self.busy:
            self.stop_flag = True
            self._set_status("正在停止…")
            self._log("[!] 收到停止请求，当前文件处理完就停", "warn")

    def _progress(self, i, n, path, count):
        if self.stop_flag:
            raise RuntimeError("__STOP__")
        self.queue.put(("log", "[%2d/%2d] %-52s %s" % (
            i, n, os.path.basename(path)[:52],
            ("%d 张发票" % count) if count else "未识别")))
        self.queue.put(("prog", int(i * 100 / max(n, 1))))

    def _worker(self):
        try:
            res = core.parse_many(self.files, progress=self._progress)
            self.queue.put(("done", res))
        except RuntimeError as e:
            if "__STOP__" in str(e):
                self.queue.put(("stopped", None))
            else:
                self.queue.put(("error", traceback.format_exc()))
        except Exception:                           # noqa: BLE001
            self.queue.put(("error", traceback.format_exc()))

    # ------------------------------------------------------------------
    # 队列轮询
    # ------------------------------------------------------------------
    def _poll(self):
        if not self._alive:
            return
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "prog":
                    self.progress.configure(value=payload)
                elif kind == "done":
                    self._on_done(payload)
                elif kind == "stopped":
                    self._on_stopped()
                elif kind == "error":
                    self._on_error(payload)
        except queue.Empty:
            pass
        self.root.after(60, self._poll)

    def _on_done(self, res):
        self.busy = False
        self.btn_run.state(["!disabled"])
        self.btn_stop.state(["disabled"])
        self.progress.configure(value=100)
        self.raw_invoices = list(res["invoices"])
        self.skipped_files = [f for f in res["per_file"] if not f["count"]]
        self.sort_state = {"summary": (None, False), "detail": (None, False)}
        self.detail_rows = []
        self.dup_numbers = set()
        self._clear_tables()
        _d, _ok = self._parse_start_date(quiet=True)
        if not _ok:
            self.date_var.set("")
            self._log("[!] 开票日期格式不对，本次不按日期筛选", "warn")
        removed_dup, removed_date = self._apply_filters(log=False)
        s = core.summarize(self._checked_invoices())

        for f in self.skipped_files:
            self._log("[!] 未识别出发票：%s（%s）" % (f["file"], f["note"]), "warn")
        for f in res.get("failed", []):
            self._log("[×] 解析失败：%s（%s）" % (f["file"], f["error"]), "err")
        raw_dups = core.find_duplicates(self.raw_invoices)
        if raw_dups:
            msg = "原始数据发现重复发票号码 %d 组" % len(raw_dups)
            msg += ("，已按发票号码自动去重"
                    if self.dedup_var.get() else "（未去重，汇总表标红）")
            self._log("[!] " + msg, "warn")
        if removed_date:
            self._log("按开票日期（%s 至今）移除了 %d 张" % (
                self.date_var.get().strip(), removed_date), "warn")
        if s["count"]:
            self._log("完成：%d 张发票 / %d 条明细 / 价税合计 %s 元" % (
                s["count"], s["items"], core.fmt_money(s["total"])), "ok")
            self._set_status("提取完成：%d 张（去重 -%d / 日期 -%d），%d 条明细，¥%s" % (
                s["count"], removed_dup, removed_date, s["items"],
                core.fmt_money(s["total"])))
        elif self.raw_invoices:
            self._log("[!] 筛选后没有发票（去重/开票日期）", "warn")
            self._set_status("筛选后没有发票 —— 检查开票日期或去重条件")
        else:
            self._log("[!] 没有提取到发票", "err")
            self._set_status("没有提取到发票 —— 确认选的是 PDF 电子发票（不是扫描图片）")
            messagebox.showwarning(
                APP_TITLE,
                "这些 PDF 里没有识别出发票。\n\n"
                "可能原因：\n"
                "· 是扫描件/图片（没有文字层）\n"
                "· 不是发票（如账单、报销单）\n"
                "· 版式暂不支持（详情看「运行日志」）")
        for b in (self.btn_word, self.btn_pdf, self.btn_pdf500, self.btn_excel, self.btn_csv, self.btn_json, self.btn_copy):
            b.state(["!disabled"] if self._checked_invoices() else ["disabled"])
        self.btn_open.state(["!disabled"] if self.files else ["disabled"])
        self.notebook.select(0 if self.invoices else 2)

    def _enable_actions(self, has_data: bool):
        for b in (self.btn_word, self.btn_pdf, self.btn_pdf500, self.btn_excel,
                  self.btn_csv, self.btn_json, self.btn_copy):
            b.state(["!disabled"] if has_data else ["disabled"])
        self.btn_open.state(["!disabled"] if self.files else ["disabled"])
        self.btn_record.state(["!disabled"] if self.invoices else ["disabled"])

    def _on_stopped(self):
        self.busy = False
        self.btn_run.state(["!disabled"])
        self.btn_stop.state(["disabled"])
        self._set_status("已停止")
        self._log("[!] 已停止（结果未更新）", "warn")

    def _on_error(self, tb):
        self.busy = False
        self.btn_run.state(["!disabled"])
        self.btn_stop.state(["disabled"])
        self._set_status("出错了")
        self._log("[×] 出错：\n" + tb, "err")
        messagebox.showerror(APP_TITLE, "提取失败：\n\n%s" % tb.strip().splitlines()[-1])

    # ------------------------------------------------------------------
    # 渲染
    # ------------------------------------------------------------------
    def _clear_tables(self):
        for t in (self.tree_sum, self.tree_detail):
            t.delete(*t.get_children())

    def _render(self):
        # ★ 窗口还没真正映射/布局好就 insert 行，Tk 会留下"表头错位 + 第一行被切"
        #   的残影（打包后启动尤其明显）。所以先等 Treeview 映射出真实宽度再画。
        if not self._alive:
            return
        tree = self.tree_sum
        if (not tree.winfo_ismapped() or tree.winfo_width() <= 1) and not self._render_queued:
            self._render_queued = True
            self.root.after(60, self._deferred_render)
            return
        self._render_queued = False
        self._render_summary()
        checked = self._checked_invoices()
        self.detail_rows = core.flatten_rows(checked, classify=self.classify)
        self._render_detail()
        self._update_stats(checked)
        self.root.after(20, self._remap_trees)

    def _deferred_render(self):
        self._render_queued = False
        self._render()

    def _remap_trees(self):
        """
        强制 Treeview 重新映射一次。
        Tk 有个坑: 窗口第一次显示前 insert 行, 表头会留下"错位/被切"的残影,
        把表格 unmap 再 map 一次会让它重算布局。
        """
        if not self._alive:
            return
        for tree in (self.tree_sum, self.tree_detail):
            try:
                tree.grid_remove()
                tree.update_idletasks()
                tree.grid(row=0, column=0, sticky="nsew")
                tree.update_idletasks()
            except tk.TclError:
                pass

    def _render_summary(self):
        tree = self.tree_sum
        tree.delete(*tree.get_children())
        self._inv_by_iid = {}
        col, rev = self.sort_state["summary"]
        invs = list(self.invoices)
        if col:
            invs = self._sorted(invs, col, rev, self._sum_key)
        for n, inv in enumerate(invs, 1):
            warn = "；".join(inv.get("warnings") or [])
            checked = bool(inv.get("_checked", True))
            locked = bool(inv.get("_locked"))
            lock_text = ("锁定" if not checked else "已勾选") if locked else ""
            vals = (
                "☑" if checked else "☐",
                lock_text,
                n, inv.get("invoice_no") or "—", inv.get("date") or "",
                self._goods_text(inv), inv.get("buyer") or "",
                core.fmt_money(core.invoice_amount(inv)),
                len(inv.get("items") or []),
                core.source_label(inv), warn,
            )
            iid = "i%d" % id(inv)
            self._inv_by_iid[iid] = inv
            tree.insert("", "end", iid=iid, values=vals,
                        tags=tuple(self._summary_tags(inv, n)))
        self._refresh_arrows("summary", self.sum_defs)

    def _render_detail(self):
        tree = self.tree_detail
        tree.delete(*tree.get_children())
        self._row_by_iid = {}
        rows = list(self.detail_rows)
        col, rev = self.sort_state["detail"]
        if col:
            rows = self._sorted(rows, col, rev, self._detail_key)
        for n, r in enumerate(rows, 1):
            tags = ["even" if n % 2 == 0 else "odd"]
            if r.get("remark") == core.NON_REIMBURSABLE_REMARK:
                tags.append("noreimb")
            vals = (
                n, r["invoice_no"] or "—", r["date"], r["seller"],
                r["name"], r["remark"], r["spec"], r["unit"], r["qty"],
                core.fmt_price(r["price"]),
                core.fmt_money(r["amount"]), r["rate"], core.fmt_money(r["tax"]),
                core.fmt_money(r["subtotal"]), r["source"],
            )
            iid = "d%d" % id(r)
            self._row_by_iid[iid] = r
            tree.insert("", "end", iid=iid, values=vals, tags=tuple(tags))
        self._refresh_arrows("detail", self.detail_defs)

    def _sorted(self, rows, col, rev, keyfn):
        def key(item):
            return keyfn(item, col)
        try:
            return sorted(rows, key=key, reverse=rev)
        except TypeError:
            return sorted(rows, key=lambda x: str(keyfn(x, col)), reverse=rev)

    @staticmethod
    def _num(v, default=-1e18):
        try:
            return float(str(v).replace(",", "").strip())
        except Exception:                           # noqa: BLE001
            return default

    @staticmethod
    def _goods_text(inv):
        """一张发票的商品名称（去重后按顿号连接），给汇总表用。"""
        names = []
        for it in inv.get("items") or []:
            if core.is_summary_item(it):
                continue
            nm = " ".join(str(it.get("name") or "").split())
            if nm and nm not in names:
                names.append(nm)
        return "、".join(names)

    def _sum_key(self, inv, col):
        if col == "pick":
            return 1 if inv.get("_checked", True) else 0
        if col == "lock":
            return 1 if inv.get("_locked") else 0
        if col == "idx":
            return 0
        if col == "invoice_no":
            return str(inv.get("invoice_no") or "")
        if col == "date":
            return str(inv.get("date") or "")
        if col == "buyer":
            return str(inv.get("buyer") or "")
        if col == "goods":
            return self._goods_text(inv).lower()
        if col == "total":
            return core.invoice_amount(inv)
        if col == "items":
            return len(inv.get("items") or [])
        if col == "source":
            return str(inv.get("file") or "")
        if col == "warn":
            return "；".join(inv.get("warnings") or [])
        return ""

    def _detail_key(self, r, col):
        if col == "index":
            return r.get("index", 0)
        if col in ("amount", "tax", "subtotal"):
            return r.get(col) if r.get(col) is not None else -1e18
        if col in ("qty", "price"):
            return self._num(r.get(col))
        if col == "rate":
            return str(r.get("rate") or "")
        return str(r.get(col) or "")

    def _sort_by(self, which, col):
        cur, rev = self.sort_state[which]
        rev = (not rev) if cur == col else False
        self.sort_state[which] = (col, rev)
        if which == "summary":
            self._render_summary()
        else:
            self._render_detail()

    def _refresh_arrows(self, which, defs):
        tree = self.tree_sum if which == "summary" else self.tree_detail
        cur, rev = self.sort_state[which]
        for key, title, _w, _a, _n in defs:
            text = title + (" ▲" if rev else " ▼") if key == cur else title
            tree.heading(key, text=text)

    # ------------------------------------------------------------------
    # 导出 / 复制 / 打开
    # ------------------------------------------------------------------
    def _batch_dir(self) -> str:
        """以当前 PDF 所在文件夹为基准目录（优先已勾选的第一张）。"""
        for inv in self._checked_invoices():
            p = inv.get("path")
            if p:
                return os.path.dirname(os.path.abspath(p))
        for inv in self.invoices:
            p = inv.get("path")
            if p:
                return os.path.dirname(os.path.abspath(p))
        for p in self.files:
            if p:
                return os.path.dirname(os.path.abspath(p))
        return app_dir()

    def _export_dir(self):
        return self._batch_dir()

    def _default_name(self, ext):
        return os.path.join(self._export_dir(),
                            "发票信息提取_%s.%s" % (time.strftime("%Y%m%d-%H%M"), ext))

    def _need_data(self) -> bool:
        if not self.invoices:
            messagebox.showinfo(APP_TITLE, "还没有提取到发票，先选择/拖入 PDF 吧。")
            return False
        return True

    def export_word(self):
        """按主界面四类生成四份入库单：横向/纵向 × 专用材料/测试加工。"""
        invs = self._need_checked()
        if not invs:
            return
        tpl_default = default_template()
        if not os.path.isfile(tpl_default):
            messagebox.showerror(APP_TITLE, "找不到入库单模板：\n%s\n\n请把 空白模板.docx 放在程序旁边。" % tpl_default)
            return
        # 默认输出到"当前这批发票所在的文件夹\入库单"，避免换批次时写进上一批目录
        out_default = word_export.default_out_dir(invs)
        s = self.s

        win = tk.Toplevel(self.root)
        win.title("生成四份入库单 Word")
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("%dx%d" % (int(760 * s), int(390 * s)))
        win.minsize(int(680 * s), int(360 * s))
        win.grab_set()

        body = tk.Frame(win, bg=BG)
        body.pack(fill="both", expand=True, padx=int(20 * s), pady=int(16 * s))
        body.columnconfigure(1, weight=1)

        tk.Label(body, text="把当前勾选的 %d 张发票生成四份入库单" % len(invs),
                 bg=BG, fg=INK, font=(FONT, 12, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w")
        tk.Label(body, text="横向专用材料 / 纵向专用材料 / 横向测试加工 / 纵向测试加工，各一份，对应主界面四个小项目。\n"
                           "一张发票只写一行、整张票不拆开，数量统一 1，金额直接取发票右下角价税合计、税额留空；\n"
                           "跨类发票整张归入金额最大的类别；四份入库单都按下面选择的顺序排序；合并 PDF 也默认金额从小到大。",
                 bg=BG, fg=MUTED, font=(FONT, 9), justify="left").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(int(4 * s), int(14 * s)))

        tpl_var = tk.StringVar(value=tpl_default)
        out_var = tk.StringVar(value=out_default)

        def label(r, text):
            tk.Label(body, text=text, bg=BG, fg=INK, font=(FONT, 9)).grid(
                row=r, column=0, sticky="w", pady=int(5 * s))

        label(2, "模板")
        ttk.Entry(body, textvariable=tpl_var).grid(
            row=2, column=1, sticky="ew", padx=int(8 * s))

        def pick_tpl():
            d = os.path.dirname(tpl_var.get()) or app_dir()
            p = filedialog.askopenfilename(title="选择入库单模板", initialdir=d,
                                           filetypes=[("Word 文档", "*.docx")])
            if p:
                tpl_var.set(p)
        ttk.Button(body, text="选择…", command=pick_tpl).grid(
            row=2, column=2, padx=(int(8 * s), 0))

        label(3, "输出目录")
        ttk.Entry(body, textvariable=out_var).grid(
            row=3, column=1, sticky="ew", padx=int(8 * s), pady=int(5 * s))

        def pick_out():
            d = out_var.get() if os.path.isdir(out_var.get()) else None
            p = filedialog.askdirectory(title="选择入库单输出目录", initialdir=d)
            if p:
                out_var.set(p)
        ttk.Button(body, text="选择…", command=pick_out).grid(
            row=3, column=2, padx=(int(8 * s), 0))

        sort_var = tk.StringVar(value="金额 从小到大")
        sort_map = SORT_OPTIONS
        label(4, "排序")
        ttk.Combobox(body, textvariable=sort_var, values=list(sort_map),
                     state="readonly").grid(
            row=4, column=1, columnspan=2, sticky="w", padx=int(8 * s))
        tk.Label(body, text="金额 = 入库单该行的金额小计；同一金额再按开票日期、发票号排序。",
                 bg=BG, fg=MUTED, font=(FONT, 8)).grid(
            row=5, column=1, columnspan=2, sticky="w", padx=int(8 * s))

        tk.Label(body, text="分类规则：%s" % (self.classify_path or "内置默认"),
                 bg=BG, fg=MUTED, font=(FONT, 8), anchor="w").grid(
            row=6, column=0, columnspan=3, sticky="ew", pady=(int(10 * s), 0))

        btns = tk.Frame(win, bg=BG)
        btns.pack(fill="x", padx=int(20 * s), pady=(0, int(16 * s)))
        ttk.Button(btns, text="取消", command=win.destroy).pack(
            side="right", padx=(int(6 * s), 0))
        gen_btn = ttk.Button(btns, text="生成四份 Word", style="Primary.TButton")
        gen_btn.pack(side="right")

        def do_generate():
            tpl = tpl_var.get().strip()
            out_dir = out_var.get().strip()
            if not tpl or not os.path.isfile(tpl):
                messagebox.showerror(APP_TITLE, "模板文件不存在：\n%s" % tpl, parent=win)
                return
            if not out_dir:
                messagebox.showerror(APP_TITLE, "请填写输出目录", parent=win)
                return
            gen_btn.state(["disabled"])
            win.configure(cursor="watch")
            win.update_idletasks()
            try:
                sort_key = sort_map.get(sort_var.get(), "amount_asc")
                res = word_export.generate(invs, self.classify, out_dir, tpl,
                                           sort_by=sort_key)
            except Exception as e:                  # noqa: BLE001
                gen_btn.state(["!disabled"])
                win.configure(cursor="")
                self._log("[×] 生成 Word 失败：%s" % e, "err")
                messagebox.showerror(APP_TITLE, "生成失败：\n%s" % e, parent=win)
                return

            lat_mat, lat_test, long_mat, long_test, _nr, _uncat, _entity = self._group_totals()
            ui_total = lat_mat + lat_test + long_mat + long_test
            word_total = sum(core.to_cents(str(info["total"])) or 0
                             for info in res["groups"].values() if info)
            total_mismatch = ui_total != word_total
            if total_mismatch:
                self._log("[!] 四类合计不一致：主界面 ¥%s / 入库单 ¥%s" % (
                    core.fmt_money(ui_total), core.fmt_money(word_total)), "warn")
            if res.get("mixed_invoices"):
                self._log("混合发票 %d 张：整张按金额最大的类别归入，未拆单" %
                          res["mixed_invoices"], "info")

            gen_btn.state(["!disabled"])
            win.configure(cursor="")
            win.destroy()
            self.notebook.select(0)

            self._log("入库单排序：%s" % sort_var.get(), "info")
            for grp, info in res["groups"].items():
                self._log("已生成 Word【%s】：%d 行，合计 %s 元%s → %s" % (
                    grp, info["rows"], info["total"],
                    "（内容无变化，未改动）" if info.get("unchanged") else "",
                    info["path"]), "ok" if info["rows"] else "info")
            if res.get("service_items"):
                self._log("测试加工 %d 项已写入对应测试加工入库单" % res["service_items"], "info")
            if res.get("non_reimbursable"):
                self._log("[!] %d 项无法报销商品已从四份入库单剔除（按「无法报销」规则）"
                          % res["non_reimbursable"], "warn")
            for w in res["warnings"]:
                self._log("[!] %s" % w, "warn")

            lines = ["已生成四份入库单："]
            lines.append("排序：%s" % sort_var.get())
            for grp, info in res["groups"].items():
                lines.append("· %s：%d 行，合计 ¥%s" % (grp, info["rows"], info["total"]))
            if res.get("non_reimbursable"):
                lines.append("· 已剔除无法报销商品 %d 项（按「无法报销」规则）"
                             % res["non_reimbursable"])
            if res.get("mixed_invoices"):
                lines.append("· 混合发票 %d 张：整张按金额最大的类别归入，不拆单"
                             % res["mixed_invoices"])
            if total_mismatch:
                lines.append("⚠ 四类合计不一致：主界面 ¥%s / 入库单 ¥%s，请把这份日志发给我。"
                             % (core.fmt_money(ui_total), core.fmt_money(word_total)))
            lines.append("")
            lines.append("输出目录：\n%s" % out_dir)
            lines.append("")
            lines.append("现在打开输出文件夹吗？")
            if messagebox.askyesno(APP_TITLE, "\n".join(lines)):
                open_path(out_dir)

        gen_btn.configure(command=do_generate)
        win.bind("<Escape>", lambda e: win.destroy())
        win.bind("<Return>", lambda e: do_generate())
        win.update_idletasks()
        try:
            px, py = self.root.winfo_rootx(), self.root.winfo_rooty()
            pw, ph = self.root.winfo_width(), self.root.winfo_height()
            ww, wh = win.winfo_width(), win.winfo_height()
            win.geometry("+%d+%d" % (px + max(0, (pw - ww) // 2), py + max(0, (ph - wh) // 2)))
        except Exception:                           # noqa: BLE001
            pass
        win.focus_force()

    def export_xlsx(self):
        invs = self._need_checked()
        if not invs:
            return
        path = filedialog.asksaveasfilename(
            title="导出 Excel（只导出已勾选的发票）", defaultextension=".xlsx",
            initialdir=self._export_dir(), initialfile=os.path.basename(self._default_name("xlsx")),
            filetypes=[("Excel 工作簿", "*.xlsx")])
        if not path:
            return
        try:
            core.export_xlsx(invs, path, classify=self.classify)
        except Exception as e:                      # noqa: BLE001
            self._log("[×] 导出 Excel 失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "导出失败：\n%s" % e)
            return
        self.cfg["export_dir"] = os.path.dirname(path)
        save_config(self.cfg)
        self._log("已导出 Excel：%s" % path, "ok")
        self._set_status("已导出：%s" % os.path.basename(path))
        if messagebox.askyesno(APP_TITLE, "导出成功：\n%s\n\n现在打开吗？" % path):
            open_path(path)

    def export_csv(self):
        invs = self._need_checked()
        if not invs:
            return
        path = filedialog.asksaveasfilename(
            title="导出 CSV（只导出已勾选的发票，会生成“汇总”和“明细”两个文件）",
            defaultextension=".csv",
            initialdir=self._export_dir(), initialfile=os.path.basename(self._default_name("csv")),
            filetypes=[("CSV 文件", "*.csv")])
        if not path:
            return
        try:
            outs = core.export_csv(invs, path, classify=self.classify)
        except Exception as e:                      # noqa: BLE001
            self._log("[×] 导出 CSV 失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "导出失败：\n%s" % e)
            return
        self.cfg["export_dir"] = os.path.dirname(path)
        save_config(self.cfg)
        for p in outs:
            self._log("已导出 CSV：%s" % p, "ok")
        self._set_status("已导出 %d 个 CSV" % len(outs))
        if messagebox.askyesno(APP_TITLE, "导出成功：\n%s\n\n现在打开文件夹吗？" %
                               "\n".join(os.path.basename(p) for p in outs)):
            open_path(os.path.dirname(outs[0]))

    def export_json(self):
        invs = self._need_checked()
        if not invs:
            return
        path = filedialog.asksaveasfilename(
            title="导出 JSON（只导出已勾选的发票）", defaultextension=".json",
            initialdir=self._export_dir(), initialfile=os.path.basename(self._default_name("json")),
            filetypes=[("JSON 文件", "*.json")])
        if not path:
            return
        try:
            core.export_json(invs, path)
        except Exception as e:                      # noqa: BLE001
            messagebox.showerror(APP_TITLE, "导出失败：\n%s" % e)
            return
        self.cfg["export_dir"] = os.path.dirname(path)
        save_config(self.cfg)
        self._log("已导出 JSON：%s" % path, "ok")
        self._set_status("已导出：%s" % os.path.basename(path))

    @staticmethod
    def _sort_label(sort_by: str) -> str:
        for label, key in SORT_OPTIONS.items():
            if key == sort_by:
                return label
        return "金额 从小到大"

    @staticmethod
    def _sort_invoices(invs, sort_by: str = "amount_asc"):
        def date_key(x):
            return (str(x.get("date") or "9999-99-99"),
                    str(x.get("invoice_no") or ""))

        if sort_by == "date_desc":
            return sorted(invs, key=date_key, reverse=True)
        if sort_by == "date_asc":
            return sorted(invs, key=date_key)
        if sort_by == "amount_desc":
            return sorted(invs, key=lambda x: (-core.invoice_amount(x),) + date_key(x))
        return sorted(invs, key=lambda x: (core.invoice_amount(x),) + date_key(x))

    def _ask_pdf_sort(self, title: str, message: str):
        """弹出合并 PDF 排序选择框；默认金额从小到大。取消返回 None。"""
        s = self.s
        win = tk.Toplevel(self.root)
        win.title(title)
        win.configure(bg=BG)
        win.transient(self.root)
        win.geometry("%dx%d" % (int(520 * s), int(220 * s)))
        win.minsize(int(460 * s), int(200 * s))
        win.grab_set()

        body = tk.Frame(win, bg=BG)
        body.pack(fill="both", expand=True, padx=int(18 * s), pady=int(16 * s))
        tk.Label(body, text=message, bg=BG, fg=INK, font=(FONT, 10),
                 justify="left", anchor="w").pack(fill="x")
        var = tk.StringVar(value="金额 从小到大")
        tk.Label(body, text="排序", bg=BG, fg=INK, font=(FONT, 9)).pack(
            anchor="w", pady=(int(12 * s), int(3 * s)))
        ttk.Combobox(body, textvariable=var, values=list(SORT_OPTIONS),
                     state="readonly").pack(fill="x")
        result = {"sort_by": None}

        def ok():
            result["sort_by"] = SORT_OPTIONS.get(var.get(), "amount_asc")
            win.destroy()

        btns = tk.Frame(win, bg=BG)
        btns.pack(fill="x", padx=int(18 * s), pady=(0, int(14 * s)))
        ttk.Button(btns, text="取消", command=win.destroy).pack(
            side="right", padx=(int(6 * s), 0))
        ttk.Button(btns, text="导出 PDF", style="Primary.TButton",
                   command=ok).pack(side="right")
        win.bind("<Return>", lambda e: ok())
        win.bind("<Escape>", lambda e: win.destroy())
        win.update_idletasks()
        try:
            px, py = self.root.winfo_rootx(), self.root.winfo_rooty()
            pw, ph = self.root.winfo_width(), self.root.winfo_height()
            ww, wh = win.winfo_width(), win.winfo_height()
            win.geometry("+%d+%d" % (px + max(0, (pw - ww) // 2),
                                     py + max(0, (ph - wh) // 2)))
        except Exception:                           # noqa: BLE001
            pass
        win.focus_force()
        self.root.wait_window(win)
        return result["sort_by"]

    def _split_pdf_groups(self, invs, sort_by: str = "amount_asc"):
        """按四类拆发票；一张发票只归一个类别，整张票不拆开。"""
        invs, _removed_dups = core.dedup_invoices(invs)
        groups = {k: [] for k in PDF_GROUP_KEYS}
        skipped, mixed, warnings = [], [], []
        for inv in invs:
            has_nr = False
            for it in word_export.annotate_invoice_items(inv, self.classify):
                rm, _kw = word_export.effective_item_remark(it, self.classify)
                if rm == core.NON_REIMBURSABLE_REMARK:
                    has_nr = True
            if has_nr:
                warnings.append("%s 含无法报销商品，PDF 仍含整张发票" %
                                (inv.get("invoice_no") or inv.get("file") or ""))
            present = word_export.invoice_group_indexes(inv, self.classify)
            if not present:
                skipped.append(inv)
                continue
            idx = word_export.invoice_group_index(inv, self.classify)
            key = PDF_GROUP_KEYS[idx]
            groups[key].append(inv)
            if len(present) > 1:
                mixed.append((inv, [PDF_GROUP_KEYS[i] for i in present]))
        for k in list(groups):
            groups[k] = self._sort_invoices(groups[k], sort_by)
        return groups, skipped, mixed, warnings

    @staticmethod
    def _unique_pdf_path(folder, label, stamp):
        base = "%s发票合并_%s" % (label, stamp)
        path = os.path.join(folder, base + ".pdf")
        n = 2
        while os.path.exists(path):
            path = os.path.join(folder, "%s_%d.pdf" % (base, n))
            n += 1
        return path

    def export_pdf(self):
        """按主界面四类分别合并发票 PDF，按弹窗所选排序（默认金额从小到大）。"""
        invs = self._need_checked()
        if not invs:
            return
        sort_by = self._ask_pdf_sort(
            "导出四类合并 PDF",
            "选择四类合并发票 PDF 的排序方式；默认金额从小到大。")
        if not sort_by:
            return
        groups, skipped, mixed, split_warns = self._split_pdf_groups(
            invs, sort_by=sort_by)
        if not any(groups.values()):
            messagebox.showinfo(
                APP_TITLE,
                "当前勾选的发票没有可归入四类的明细。\n\n"
                "可能都是「无法报销」，或没有商品明细。")
            return
        out_dir = os.path.join(self._batch_dir(), "打印用PDF")
        try:
            os.makedirs(out_dir, exist_ok=True)
        except Exception as e:                      # noqa: BLE001
            messagebox.showerror(APP_TITLE, "无法创建输出文件夹：\n%s\n\n%s" % (out_dir, e))
            return
        stamp = time.strftime("%Y%m%d_%H%M%S")
        results, errors = [], []
        sort_label = self._sort_label(sort_by)
        self._log("合并 PDF 排序：%s" % sort_label, "info")
        self._set_status("正在按%s合并四类发票…" % sort_label)
        self.root.update_idletasks()
        for label in PDF_GROUP_KEYS:
            items = groups[label]
            if not items:
                self._log("【%s】没有发票，未生成合并 PDF" % label, "info")
                continue
            path = self._unique_pdf_path(out_dir, label, stamp)
            try:
                res = core.merge_invoices_pdf(items, path)
            except Exception as e:                  # noqa: BLE001
                errors.append("%s：%s" % (label, e))
                self._log("[×] 合并【%s】失败：%s" % (label, e), "err")
                continue
            res["label"] = label
            res["path"] = path
            results.append(res)
            self._log("已合并【%s】发票：%d 张 / %d 页 → %s" % (
                label, res["invoices"], res["pages"], path), "ok")
            if res.get("missing"):
                self._log("[!] 【%s】跳过源文件缺失：%s" % (
                    label, "；".join(res["missing"])), "warn")
            if res.get("duplicate_pages"):
                self._log("[!] 【%s】跳过重复页 %d 页" % (
                    label, res["duplicate_pages"]), "warn")
        if not results:
            messagebox.showerror(APP_TITLE, "没有生成 PDF：\n%s" % "\n".join(errors))
            self._set_status("合并 PDF 失败")
            return
        if skipped:
            self._log("[!] %d 张发票没有可归入四类的明细，已跳过：%s" % (
                len(skipped), "、".join(
                    (x.get("invoice_no") or x.get("file") or "") for x in skipped[:10])), "warn")
        for inv, cats in mixed[:10]:
            self._log("[!] %s 同时含多类明细（%s），已分别放入对应 PDF" % (
                inv.get("invoice_no") or inv.get("file") or "", " / ".join(cats)), "warn")
        for w in split_warns:
            self._log("[!] " + w, "warn")

        lines = ["已按%s合并四类发票：" % sort_label]
        for res in results:
            lines.append("· %s：%d 张，%d 页\n  %s" % (
                res["label"], res["invoices"], res["pages"], res["path"]))
        for label in PDF_GROUP_KEYS:
            if not groups[label]:
                lines.append("· %s：没有发票，未生成" % label)
        if skipped:
            lines.append("\n跳过 %d 张（没有可归类明细/全是无法报销）" % len(skipped))
        if mixed:
            lines.append("另有 %d 张同时含多类明细，已分别放入对应 PDF（详见运行日志）" % len(mixed))
        if errors:
            lines.append("\n失败：\n" + "\n".join(errors))
        lines.append("\n输出文件夹：\n%s" % out_dir)
        lines.append("文件名已带时间戳，不会覆盖旧文件。")
        self._set_status("已导出：%s" % " / ".join(
            "%s %d 页" % (r["label"], r["pages"]) for r in results))
        if messagebox.askyesno(APP_TITLE, "\n".join(lines) + "\n\n现在打开输出文件夹吗？"):
            open_path(out_dir)

    def export_pdf_500(self):
        """把勾选发票中价税合计 >= 500 元的整张发票合并成一个 PDF。"""
        invs = self._need_checked()
        if not invs:
            return
        invs, _removed_dups = core.dedup_invoices(invs)
        big = [x for x in invs if core.invoice_amount(x) >= 50000]
        if not big:
            messagebox.showinfo(
                APP_TITLE,
                "当前勾选发票中没有 500 元以上（含 500 元）的发票。")
            return
        sort_by = self._ask_pdf_sort(
            "导出500以上 PDF",
            "选择 500 元以上发票合并 PDF 的排序方式；默认金额从小到大。")
        if not sort_by:
            return
        sort_label = self._sort_label(sort_by)
        big = self._sort_invoices(big, sort_by)
        out_dir = os.path.join(self._batch_dir(), "打印用PDF")
        try:
            os.makedirs(out_dir, exist_ok=True)
        except Exception as e:                      # noqa: BLE001
            messagebox.showerror(APP_TITLE, "无法创建输出文件夹：\n%s\n\n%s" % (out_dir, e))
            return
        stamp = time.strftime("%Y%m%d_%H%M%S")
        path = self._unique_pdf_path(out_dir, "500以上", stamp)
        self._log("500以上 PDF 排序：%s" % sort_label, "info")
        self._set_status("正在按%s合并 500 元以上发票…" % sort_label)
        self.root.update_idletasks()
        try:
            res = core.merge_invoices_pdf(big, path)
        except Exception as e:                      # noqa: BLE001
            self._set_status("合并 500 元以上发票失败")
            self._log("[×] 合并 500 元以上发票失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "合并 500 元以上发票失败：\n%s" % e)
            return
        total = sum(core.invoice_amount(x) for x in big)
        self._log("已合并 500 元以上发票：%d 张 / %d 页 / 合计 %s 元 → %s" % (
            res["invoices"], res["pages"], core.fmt_money(total), path), "ok")
        if res.get("missing"):
            self._log("[!] 500 元以上 PDF 跳过源文件缺失：%s" %
                      "；".join(res["missing"]), "warn")
        if res.get("duplicate_pages"):
            self._log("[!] 500 元以上 PDF 跳过重复页 %d 页" %
                      res["duplicate_pages"], "warn")
        lines = [
            "已按%s合并 500 元以上（含 500 元）发票：" % sort_label,
            "共 %d 张 / %d 页，价税合计 ¥%s" % (
                res["invoices"], res["pages"], core.fmt_money(total)),
            "",
        ]
        for x in big:
            lines.append("· %s  %s  ¥%s" % (
                x.get("invoice_no") or "(无号码)",
                x.get("date") or "",
                core.fmt_money(core.invoice_amount(x))))
        lines.append("")
        lines.append("输出文件：\n%s" % path)
        lines.append("")
        lines.append("现在打开输出文件夹吗？")
        self._set_status("已导出 500 元以上发票 PDF：%d 张 / %d 页" % (
            res["invoices"], res["pages"]))
        if messagebox.askyesno(APP_TITLE, "\n".join(lines)):
            open_path(out_dir)

    def export_rules_xlsx(self):
        """把当前分类规则（含「无法报销」关键词）覆盖写入固定规则表。"""
        try:
            res = rules_export.export_rules_xlsx(
                self.rules, self.rules_xlsx, self.classify_path or "")
        except Exception as e:                      # noqa: BLE001
            self._log("[×] 导出分类规则 xlsx 失败：%s" % e, "err")
            messagebox.showerror(APP_TITLE, "导出分类规则 xlsx 失败：\n%s" % e)
            return
        self._log("已导出分类规则 xlsx：%d 条规则 / %d 个关键词 / %d 条记录 → %s" % (
            res["rules"], res["keywords"], res["records"], res["path"]), "ok")
        self._set_status("已更新分类规则 xlsx：%d 条规则，%d 个关键词" % (
            res["rules"], res["keywords"]))
        if messagebox.askyesno(
                APP_TITLE,
                "分类规则表已覆盖更新：\n%s\n\n"
                "规则 %d 条 / 关键词 %d 个 / 无法报销记录 %d 条\n\n现在打开吗？" % (
                    res["path"], res["rules"], res["keywords"], res["records"])):
            open_path(res["path"])

    def _tab(self) -> str:
        return "summary" if self.notebook.index("current") == 0 else "detail"

    def copy_table(self):
        if not self.invoices:
            return
        which = self._tab()
        tree = self.tree_sum if which == "summary" else self.tree_detail
        sel = tree.selection()
        iids = sel if sel else tree.get_children()
        if not iids:
            return
        defs = self.sum_defs if which == "summary" else self.detail_defs
        if which == "summary":
            # 复制时不要“☑/☐”这一列，粘到 Excel 里更干净
            keep = [i for i, d in enumerate(defs) if d[0] != "pick"]
            headers = [defs[i][1] for i in keep]
        else:
            keep = list(range(len(defs)))
            headers = [d[1] for d in defs]
        lines = ["\t".join(headers)]
        for iid in iids:
            vals = tree.item(iid, "values")
            lines.append("\t".join(str(vals[i]) for i in keep))
        text = "\r\n".join(lines)
        self.root.clipboard_clear()
        self.root.clipboard_append(text)
        self.root.update()
        self._set_status("已复制 %d 行到剪贴板" % len(iids))

    def _selected_file(self) -> str | None:
        which = self._tab()
        if which == "summary":
            tree = self.tree_sum
            sel = tree.selection()
            if not sel:
                return None
            inv = self._inv_by_iid.get(sel[0])
            return inv.get("path") if inv else None
        tree = self.tree_detail
        sel = tree.selection()
        if not sel:
            return None
        row = self._row_by_iid.get(sel[0])
        return row.get("path") if row else None

    def open_selected(self):
        p = self._selected_file()
        if not p or not os.path.isfile(p):
            messagebox.showinfo(APP_TITLE, "请先在表格里选中一行发票/明细")
            return
        open_path(p)

    def open_folder_of_selected(self):
        p = self._selected_file()
        if not p:
            messagebox.showinfo(APP_TITLE, "请先在表格里选中一行发票/明细")
            return
        open_path(os.path.dirname(p))

    # ------------------------------------------------------------------
    # 菜单动作
    # ------------------------------------------------------------------
    def edit_rules(self):
        path = self.classify_path
        if not path or not os.path.isfile(path):
            path = os.path.join(config_dir(), core.CLASSIFY_FILE)
            core.load_classify_rules(config_dir())
        if os.path.isfile(path):
            open_path(path)
        else:
            messagebox.showinfo(APP_TITLE, "没有找到分类规则文件")

    def reload_rules(self):
        rules, path = core.load_classify_rules(config_dir())
        if path is None:
            rules, path = core.load_classify_rules(app_dir())
        self.rules = rules or core.DEFAULT_CLASSIFY
        self.classify_path = path
        self.classify = core.make_classifier(self.rules)
        for inv in self.invoices:
            hits = self._lock_hits(inv)
            inv["_locked"] = bool(hits)
            inv["_lock_keywords"] = hits
            if hits:
                inv["_checked"] = False
        self._render_summary()
        self.detail_rows = core.flatten_rows(self._checked_invoices(), classify=self.classify)
        self._render_detail()
        self._update_stats(self._checked_invoices())
        self._log("已重新载入分类规则：%s" % (path or "内置默认"), "ok")

    def show_help(self):
        text = (
            "使用方法\n"
            "==============================\n"
            "1. 把 PDF 电子发票拖进窗口，或点「选择发票 PDF…」/「选择文件夹…」；\n"
            "2. 程序会自动逐页读取每张发票，结果显示在「发票汇总」和「商品明细」两个表里；\n"
            "   ★「发票汇总」最左边的「选」列可以单击勾选/取消（顶部有全选、全不选、反选）；\n"
            "     只有勾选的发票才计入价税合计、商品明细、Excel/CSV/JSON 和入库单 Word。\n"
            "     工具栏可填开票起始日（只保留该日至今），默认按发票号码自动去重。\n"
            "3. 点「生成入库单 Word…」生成四份入库单：横向专用材料、纵向专用材料、横向测试加工、纵向测试加工；\n"
            "   一张发票只写一行、整张票不拆开，数量统一 1，金额直接取发票右下角价税合计、税额留空；跨类整张归金额最大的类别；\n"
            "   导出时可选择开票日期正序/倒序、金额小到大/大到小；默认金额从小到大；\n"
            "   和原来的发票整理工具一致，覆盖前自动备份）；\n"
            "4. 也可以点「导出 Excel」得到两张工作表（汇总 / 明细），或导出 CSV / JSON；\n"
            "   点「导出 四类合并 PDF…」按四类分别导出 PDF（弹窗选排序，默认金额从小到大；输出到 PDF 所在文件夹\\打印用PDF）。\n"
            "   点「导出500以上 PDF…」把勾选发票中价税合计 ≥500 元的整张发票合并成一个 PDF（同样默认金额从小到大）。\n\n"
            "   点「导出分类规则 xlsx…」把当前规则（含无法报销关键词）覆盖写入同一个规则表。\n\n"
            "小技巧\n"
            "------------------------------\n"
            "· 表头可以点击排序（再点一次倒序）；\n"
            "· 单击「发票汇总」最左边的「选」列可勾选/取消，只有勾选的参与计算和导出；\n"
            "· 双击某一行，用系统默认程序打开对应的 PDF；\n"
            "· Ctrl+C 复制当前表格（含表头，可直接粘到 Excel）；\n"
            "· 一个 PDF 里合并了多张发票也能逐张识别；\n"
            "· 默认自动去重；取消「自动去重」后，重复号码整行标红，方便检查；\n"
            "· 开票日期填起始日后，只保留该日至今的发票；\n"
            "· 「分类」列按 分类规则.json 的关键词给出（纵向/横向 × 专用材料费/测试加工费）；\n"
            "  测试加工/服务：CNC/3D打印/亚克力/定制/STEP/STP/IGS/IGES 等测试加工 → 横向测试加工费；\n"
            "  线材/连接器/端子/排线/软排线/串口线/杜邦线/插头/公母头/XT30/FPC/FFC/开关/按钮/继电器/螺丝等紧固件 → 横向专用材料费；\n"
            "  开发板/开关电源/转接板/电路板等核心板卡仍 → 纵向专用材料费；\n"
            "  单项低于20元的纵向材料默认转横向；电机/步进/轴承/同步带/齿轮/开发板/集成电路/传感器等核心件保留纵向；\n"
            "  抛光液/光敏树脂/打印耗材等实体耗材 → 横向专用材料费，不按3D打印服务处理；\n"
            "  测试加工费写入单独的横向测试加工入库单，不并进材料单；\n"
            "  空白商品：实物 → 实体材料；其他空白默认横向专用材料费；同票价外费用跟随该票材料；\n"
            "  型号/规格含 cnc加工件、3D打印、定制、亚克力等 → 横向专用材料费；\n\n"
            "分类规则 / 无法报销\n"
            "------------------------------\n"
            "· 规则文件：%APPDATA%\\发票信息提取\\分类规则.json\n"
            "  菜单「工具 → 编辑分类规则.json」可直接打开，改完点「工具 → 重新载入分类规则」。\n"
            "· 现有类型：纵向专用材料费、横向专用材料费、实体材料、横向测试加工费、无法报销；\n"
            "  顺序：无法报销 → 横向专用 → 横向测试 → 纵向专用。\n"
            "· 规则按顺序匹配「品名」关键词（子串、不区分大小写），第一条命中即生效；\n"
            "  所以「无法报销」规则要放在最前面。\n"
            "· 无法报销：手机、手机膜、鼠标等私人用品；不进库单，并自动不勾选/锁定。\n"
            "· 加关键词：在对应规则的「关键词」数组里加一项（例如 \"手机\"），保存后重新载入。\n"
            "· 右键锁定：明细表右键商品 →「列入无法报销并锁定」，会直接把商品词追加到「无法报销」\n"
            "  规则并锁定整张发票；汇总表右键可按商品选择，也可自定义关键词；不需要先取消勾选。\n"
            "· 右键删除：明细表/汇总表右键商品 →「删除无法报销关键词」→ 选要删的关键词；删除后\n"
            "  立即重新分类、不再命中的发票自动恢复勾选，并自动覆盖更新规则表 xlsx。\n"
            "· 记录未勾选：把当前未勾选发票的商品词**追加**进「无法报销」规则，下次打开/重新提取时\n"
            "  命中这些词的发票自动不勾选（汇总表「状态」列显示「锁定」）；要勾选会弹警告确认。\n"
            "· 规则表：%APPDATA%\\发票信息提取\\发票分类判断规则.xlsx\n"
            "  每次导出/记录都覆盖同一个文件，不按批次新建；规则源仍是 分类规则.json。\n\n"
            "支持版式\n"
            "------------------------------\n"
            "· 全电发票（电子发票（普通发票）/（增值税专用发票））\n"
            "· 旧版增值税电子普通发票（货物或应税劳务、服务名称）\n"
            "· 扫描图片 PDF 不支持（没有文字层，需要先 OCR）\n"
        )
        self._show_text_window("使用说明", text, 720, 560)

    def show_algorithm(self):
        text = (
            "提取算法（按版式坐标）\n"
            "==============================\n"
            "1. 用 PyMuPDF 的 page.get_text('words') 取出每个词的位置：\n"
            "   (x0, y0, x1, y1, 文字)；\n"
            "2. 按 y 坐标把词聚成「视觉行」（同一行基线可能差几个 pt）；\n"
            "3. 按 x0 把每一行的词落到「列」：\n"
            "   全电发票的列边界是实测固定的（见 发票提取核心.COL_SPLITS），\n"
            "   旧版增值税发票用另一组边界（COL_SPLITS_OLD）；\n"
            "4. 找表头行（项目名称 / 规格型号）和表尾行（合计 / 价税合计），\n"
            "   两者之间的行就是商品明细；\n"
            "5. 明细行规则：\n"
            "   · 有数量或单价 → 新商品；\n"
            "   · 有金额但没数量/单价、金额为正 → 新商品（如单位为「批」）；\n"
            "   · 负数金额行（折扣）→ 并回上一个商品；\n"
            "   · 没有金额只有名称 → 折行续行，拼回原品名；\n"
            "6. 发票号码取右上角 20 位数字（旧版取「发票号码：」后的 8 位），\n"
            "   开票日期用正则 YYYY年MM月DD日；\n"
            "7. 价税合计取「价税合计」行右侧的 ¥ 金额，并与逐行\n"
            "   「金额(不含税) + 税额」交叉校验，不一致会在「提示」列标出；\n"
            "8. 多页 PDF 逐页解析：换了发票号码 / 出现第二个合计 → 视为另一张发票，\n"
            "   同一张票跨页时自动合并。\n\n"
            "金额一律换算成「分」用整数计算，避免小数误差。"
        )
        self._show_text_window("提取算法说明", text, 760, 650)

    def show_about(self):
        messagebox.showinfo(
            APP_TITLE,
            "%s  v%s\n\n"
            "把 PDF 电子发票批量提取成结构化数据（号码 / 日期 / 购销方 / 明细 / 价税合计），\n"
            "可直接生成《浙江大学科研材料入库单》Word，也可导出 Excel、CSV、JSON。\n\n"
            "解析核心从《报销发票读取填入入库单.py》的 parse_invoice() 抽取整理，\n"
            "已用工作区里的真实发票逐张回归验证。\n\n"
            "运行方式：双击 exe 即可，不需要安装 Python。\n"
            "分类规则：%s" % (APP_TITLE, core.APP_VERSION,
                             os.path.join(config_dir(), core.CLASSIFY_FILE)))

    def _show_text_window(self, title, text, w, h):
        win = tk.Toplevel(self.root)
        win.title(title)
        win.configure(bg=CARD)
        win.geometry("%dx%d" % (w, h))
        win.transient(self.root)
        txt = tk.Text(win, wrap="word", font=(FONT, 10), bg=CARD, fg=INK,
                      padx=16, pady=12, borderwidth=0, spacing3=4)
        sb = ttk.Scrollbar(win, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        txt.insert("1.0", text)
        txt.configure(state="disabled")

    # ------------------------------------------------------------------
    def _log(self, msg, tag=None):
        try:
            self.logo.insert("end", str(msg) + "\n", tag)
            self.logo.see("end")
        except Exception:                           # noqa: BLE001
            pass

    def _set_status(self, text):
        self.status_var.set(text)

    def on_close(self):
        if self.busy:
            if not messagebox.askyesno(APP_TITLE, "还在提取，确定要退出吗？"):
                return
            self.stop_flag = True
        self._alive = False
        self.root.destroy()


# ----------------------------------------------------------------------------
# 自检（打包后验证用；--windowed 的 exe 没有控制台，结果写文件）
# ----------------------------------------------------------------------------
def selftest(args) -> int:
    targets, out_dir = [], None
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--selftest":
            pass
        elif a == "--out" and i + 1 < len(args):
            out_dir = args[i + 1]
            i += 1
        elif not a.startswith("--"):
            targets.append(a)
        i += 1
    if not targets:
        targets = [app_dir()]
    out_dir = os.path.abspath(out_dir or os.path.join(app_dir(), "自检结果"))
    os.makedirs(out_dir, exist_ok=True)

    lines = []

    def log(m=""):
        lines.append(str(m))
        if sys.stdout is not None:          # --windowed 的 exe 里 stdout 是 None
            try:
                print(m, flush=True)
            except Exception:               # noqa: BLE001
                pass

    log("发票信息提取 自检  %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    log("程序目录 : %s" % app_dir())
    log("解包目录 : %s" % bundle_dir())
    log("工作目录 : %s" % os.getcwd())
    log("打包运行 : %s" % bool(getattr(sys, "frozen", False)))
    log("Python   : %s" % sys.version.split()[0])
    log("目标     : %s" % ", ".join(targets))
    log("-" * 70)
    rc = 0
    try:
        res = core.parse_many(targets)
        invs = res["invoices"]
        rules, _rpath = core.load_classify_rules(config_dir())
        classify = core.make_classifier(rules)
        for f in res["per_file"]:
            log("%-58s %s" % (f["file"][:58], "%d 张" % f["count"] if f["count"] else f["note"]))
        for inv in invs:
            log("  %-20s %-10s %-28s %10s  %d 行  %s" % (
                inv["invoice_no"] or "(无号码)", inv["date"], (inv["seller"] or "")[:28],
                core.fmt_money(core.invoice_amount(inv)), len(inv["items"]),
                core.source_label(inv)))
            for w in inv["warnings"]:
                log("      ! %s" % w)
        s = core.summarize(invs)
        log("-" * 70)
        log("共 %d 张发票 / %d 条明细 / 价税合计 %s 元" % (
            s["count"], s["items"], core.fmt_money(s["total"])))
        if invs:
            p1 = core.export_csv(invs, os.path.join(out_dir, "发票信息提取.csv"), classify=classify)
            p2 = core.export_xlsx(invs, os.path.join(out_dir, "发票信息提取.xlsx"), classify=classify)
            p3 = core.export_json(invs, os.path.join(out_dir, "发票信息提取.json"))
            log("CSV  : %s" % "、".join(os.path.basename(x) for x in p1))
            log("XLSX : %s" % os.path.basename(p2))
            log("JSON : %s" % os.path.basename(p3))
            tpl = default_template()
            if os.path.isfile(tpl):
                wr = word_export.generate(invs, classify, os.path.join(out_dir, "入库单"), tpl)
                for grp, info in wr["groups"].items():
                    if info:
                        log("WORD【%s】: %d 行, 合计 %s 元 → %s" % (
                            grp, info["rows"], info["total"], os.path.basename(info["path"])))
                    else:
                        log("WORD【%s】: 无明细, 未生成" % grp)
                if wr.get("service_items"):
                    log("WORD: %d 项测试加工已写入单独测试加工入库单" % wr["service_items"])
            else:
                log("WORD: 找不到模板 %s" % tpl)
        log("自检结果：✅ 通过")
    except Exception:                               # noqa: BLE001
        rc = 1
        log("自检结果：❌ 失败")
        log(traceback.format_exc())
    try:
        with open(os.path.join(out_dir, "自检日志.txt"), "w", encoding="utf-8") as fp:
            fp.write("\n".join(lines) + "\n")
    except OSError:
        pass
    return rc


def write_crash_log(text: str) -> None:
    try:
        p = os.path.join(app_dir(), "错误日志.txt")
        with open(p, "a", encoding="utf-8") as fp:
            fp.write("=" * 70 + "\n%s\n%s\n" % (time.strftime("%Y-%m-%d %H:%M:%S"), text))
    except OSError:
        pass


# ----------------------------------------------------------------------------
def run(initial_paths=None) -> None:
    set_dpi_aware()
    if _HAS_DND:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    App(root, initial_paths=initial_paths)
    root.mainloop()


def main() -> int:
    bootstrap_base_files()
    argv = sys.argv[1:]
    if "--selftest" in argv:
        return selftest(argv)
    paths = [a for a in argv if not a.startswith("--")]
    try:
        run(paths)
    except Exception:                               # noqa: BLE001
        tb = traceback.format_exc()
        write_crash_log(tb)
        try:
            import tkinter.messagebox as mb
            mb.showerror(APP_TITLE, "启动失败：\n\n%s\n\n详情已写入 错误日志.txt" % tb[-1500:])
        except Exception:                           # noqa: BLE001
            pass
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
