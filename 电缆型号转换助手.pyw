# -*- coding: utf-8 -*-
"""
电缆型号转换助手  —— 国网报价清单 → 江南型号（电子红本型号）一键转换

功能：
  ① 一键导入：选择（可多选）或整个文件夹导入国网 2.0 报价清单；
  ② 自动匹配：依据《国网型号 转 江南型号.xlsx》“型号数据库”，（支持国网报价清单与货物清单两种格式）
     把“物料名称”转成“国网型号 + 电子红本型号”；
  ③ 保留包号（分包名称/分包编号）、数量、单位等信息，方便直接报价；
  ④ 未匹配型号给出候选，人工确认后自动记入“用户映射库”，下次无需再处理；
  ⑤ 一键导出：报价汇总工作簿，每个清单一个 Excel。

运行环境：Windows + Python 3.9 及以上 + openpyxl（本工具自带核心逻辑）。
命令行批处理：python 电缆型号转换助手.pyw --auto <清单目录> <输出目录>
"""

from __future__ import annotations

import json
import os
import re
import sys
import time
import traceback
from typing import Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import font as tkfont
from tkinter import filedialog, messagebox, ttk

APP_TITLE = "电缆型号转换助手"
APP_VERSION = "1.6"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
USER_MAP_PATH = os.path.join(BASE_DIR, "用户映射库.json")
PRICE_LIB_PATH = os.path.join(BASE_DIR, "红本价格.json")

sys.path.insert(0, BASE_DIR)
sys.dont_write_bytecode = True   # 不在程序目录里留下 __pycache__
import converter_core as core  # noqa: E402


# --------------------------------------------------------------------------------------
# 配置
# --------------------------------------------------------------------------------------

DEFAULT_CONFIG = {
    "db_path": "",
    "user_map_path": USER_MAP_PATH,
    "last_import_dir": "",
    "last_export_dir": "",
    "last_price_dir": "",
    "last_price_file": "",
    "default_tax": 13.0,
    # 价格调整：出厂价 = 红本价×(1+cost_pct%)+cost_delta；报价 = 出厂价×(1+quote_pct%)+quote_delta
    "cost_pct": 0.0,
    "cost_delta": 0.0,
    "quote_pct": 0.0,          # 报价铜（兼容旧配置）
    "quote_delta": 0.0,
    "quote_pct_al": 0.0,       # 报价铝
    "quote_delta_al": 0.0,
}


def load_config() -> Dict[str, object]:
    cfg = dict(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        if isinstance(data, dict):
            cfg.update({k: v for k, v in data.items() if k in DEFAULT_CONFIG})
    except Exception:
        pass
    # 用户映射库路径支持相对路径（整个文件夹拷走后仍可用）
    p = str(cfg.get("user_map_path") or "").strip() or "用户映射库.json"
    if not os.path.isabs(p):
        p = os.path.join(BASE_DIR, p)
    cfg["user_map_path"] = p
    return cfg


def save_config(cfg: Dict[str, object]) -> None:
    data = dict(cfg)
    p = str(data.get("user_map_path") or "")
    if p and os.path.dirname(os.path.abspath(p)) == BASE_DIR:
        data["user_map_path"] = os.path.basename(p)
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=2)
    except Exception:
        pass


FONT_UI = "Microsoft YaHei UI"

# ---- 配色（参考“投标分析系统”那种浅灰蓝 + 白卡片 + 蓝色主按钮）----
C_BG = "#F5F7FB"          # 页面底色
C_CARD = "#FFFFFF"        # 卡片/工具条底色
C_PRIMARY = "#2563EB"     # 主色（按钮）
C_PRIMARY_DK = "#1D4ED8"
C_PRIMARY_LT = "#EFF6FF"
C_TEXT = "#1F2937"        # 主文字
C_MUTED = "#6B7280"       # 次要文字
C_BORDER = "#E5E7EB"      # 边框
C_HEAD_BG = "#F3F5F9"     # 表头底色
C_HEAD_FG = "#4B5563"     # 表头文字
C_ROW_SEL = "#DBEAFE"     # 选中行
TAG_UNMATCHED = "unmatched"
TAG_MANUAL = "manual"
TAG_MISMATCH = "mismatch"


# --------------------------------------------------------------------------------------
# 价格调整对话框（出厂价 / 报价）
# --------------------------------------------------------------------------------------

class PriceAdjustDialog(tk.Toplevel):
    """按比例或金额调整价格：正数上浮、负数下调。"""

    def __init__(self, master: "AssistantApp", title: str, hint: str,
                 pct: float = 0.0, delta: float = 0.0,
                 sample_base: Optional[float] = None,
                 after_chain=None):
        super().__init__(master)
        self.title(title)
        self.transient(master)
        self.resizable(False, False)
        self.configure(bg=C_BG)
        self.result: Optional[Tuple[float, float]] = None
        self._after_chain = after_chain      # 计算预览用：把 base 变成“本步之后”的值

        pad = {"padx": 12, "pady": 6}
        tk.Label(self, text=hint, bg=C_BG, justify="left", anchor="w",
                 font=(FONT_UI, 9), fg=C_MUTED, wraplength=430).grid(
            row=0, column=0, columnspan=3, sticky="we", **pad)

        tk.Label(self, text="按比例调整(%)", bg=C_BG, font=(FONT_UI, 10)).grid(
            row=1, column=0, sticky="e", padx=(14, 6), pady=4)
        self.var_pct = tk.StringVar(value=core.fmt_num(pct) if pct else "0")
        ttk.Entry(self, textvariable=self.var_pct, width=12).grid(
            row=1, column=1, sticky="w", pady=4)
        tk.Label(self, text="正数=上浮，负数=下调", bg=C_BG, fg=C_MUTED,
                 font=(FONT_UI, 9)).grid(row=1, column=2, sticky="w", padx=(6, 14))

        tk.Label(self, text="按金额调整(万元)", bg=C_BG, font=(FONT_UI, 10)).grid(
            row=2, column=0, sticky="e", padx=(14, 6), pady=4)
        self.var_delta = tk.StringVar(value=core.fmt_num(delta) if delta else "0")
        ttk.Entry(self, textvariable=self.var_delta, width=12).grid(
            row=2, column=1, sticky="w", pady=4)
        tk.Label(self, text="先算比例，再加减这个金额", bg=C_BG, fg=C_MUTED,
                 font=(FONT_UI, 9)).grid(row=2, column=2, sticky="w", padx=(6, 14))

        self.lbl_preview = tk.Label(self, text="", bg=C_BG, fg=C_TEXT,
                                    font=(FONT_UI, 9), justify="left", anchor="w")
        self.lbl_preview.grid(row=3, column=0, columnspan=3, sticky="we",
                              padx=14, pady=(8, 4))
        self._sample_base = sample_base if sample_base else 10.0

        bar = tk.Frame(self, bg=C_BG)
        bar.grid(row=4, column=0, columnspan=3, sticky="e", padx=12, pady=(6, 12))
        ttk.Button(bar, text="清零", command=self._reset, width=10,
                   style="Red.TButton").pack(side="left", padx=(0, 14))
        ttk.Button(bar, text="确定", command=self._ok, width=10,
                   style="Primary.TButton").pack(side="left", padx=(0, 14))
        ttk.Button(bar, text="取消", command=self.destroy, width=10,
                   style="Cancel.TButton").pack(side="left")

        self.var_pct.trace_add("write", lambda *a: self._preview())
        self.var_delta.trace_add("write", lambda *a: self._preview())
        self._preview()
        self.grab_set()
        self.update_idletasks()
        self.geometry(f"+{master.winfo_rootx() + 240}+{master.winfo_rooty() + 180}")

    def _values(self) -> Tuple[Optional[float], Optional[float]]:
        try:
            pct = float((self.var_pct.get() or "0").replace("%", "").replace("％", ""))
            delta = float((self.var_delta.get() or "0").replace(",", ""))
        except ValueError:
            return None, None
        return pct, delta

    def _preview(self):
        pct, delta = self._values()
        if pct is None:
            self.lbl_preview.config(text="输入有误：请填数字（例如 5 或 -3.5）", fg="#C00000")
            return
        base = self._sample_base
        if self._after_chain:
            before, after = self._after_chain(base, pct, delta)
        else:
            before, after = base, base * (1 + pct / 100.0) + delta
        self.lbl_preview.config(
            text=f"示例：{core.fmt_num(before, 4)} 万元  →  {core.fmt_num(after, 4)} 万元"
                 f"（{'上浮' if after >= before else '下调'} "
                 f"{core.fmt_num(abs(after - before), 4)} 万元）", fg=C_TEXT)

    def _reset(self):
        self.var_pct.set("0")
        self.var_delta.set("0")

    def _ok(self):
        pct, delta = self._values()
        if pct is None:
            messagebox.showwarning("提示", "请填写数字，例如 5 或 -3.5。", parent=self)
            return
        self.result = (pct, delta)
        self.destroy()


# --------------------------------------------------------------------------------------
# 导出对话框
# --------------------------------------------------------------------------------------

class ExportDialog(tk.Toplevel):
    """一键导出的参数选择。"""

    def __init__(self, master: "AssistantApp", default_dir: str, has_prices: bool = False):
        super().__init__(master)
        self.title("一键导出")
        self.transient(master)
        self.resizable(False, False)
        self.result: Optional[Dict[str, object]] = None
        self.configure(bg=C_BG)

        pad = {"padx": 12, "pady": 4}
        tk.Label(self, text="输出目录", font=(FONT_UI, 10, "bold"), bg=C_BG,
                 anchor="w").grid(row=0, column=0, sticky="w", **pad)
        self.var_dir = tk.StringVar(value=default_dir)
        entry = ttk.Entry(self, textvariable=self.var_dir, width=62)
        entry.grid(row=0, column=1, sticky="we", **pad)
        ttk.Button(self, text="浏览…", command=self._browse, width=8).grid(row=0, column=2, **pad)

        box = tk.LabelFrame(self, text=" 导出内容 ", font=(FONT_UI, 10, "bold"),
                            bg=C_BG, fg=C_TEXT, padx=10, pady=8)
        box.grid(row=1, column=0, columnspan=3, sticky="we", padx=12, pady=8)

        self.var_summary = tk.BooleanVar(value=True)
        self.var_supplement = tk.BooleanVar(value=True)
        self.var_sum_prices = tk.BooleanVar(value=bool(has_prices))
        self.var_per_file = tk.BooleanVar(value=True)
        self.var_formula = tk.BooleanVar(value=True)    # 默认保留计算公式（改红本价/数量自动重算）

        tk.Checkbutton(box, text="① 报价汇总工作簿（报价明细 + 按包汇总 + 型号汇总 + 未匹配清单）",
                        variable=self.var_summary, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").grid(row=0, column=0, sticky="w", pady=3)
        tk.Checkbutton(box, text="       · 每个清单单独一个 Excel，文件名 = 物资名称-省份（如 1kV架空绝缘导线-重庆.xlsx）",
                        variable=self.var_per_file, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").grid(row=1, column=0, sticky="w", padx=24, pady=1)
        tk.Checkbutton(box, text="       · 汇总表带上单价／合价（已导入红本价格时默认勾选；不勾则留空自己算）",
                        variable=self.var_sum_prices, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").grid(row=2, column=0, sticky="w", padx=24, pady=1)
        tk.Checkbutton(box, text="       · 价格写成公式（勾选后改红本价/数量会自动重算；不勾则写死数值，任何软件都能直接看到）",
                        variable=self.var_formula, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").grid(row=3, column=0, sticky="w", padx=24, pady=1)
        tk.Checkbutton(box, text="② 型号补录清单（人工确认过的新对应关系，可直接粘贴进“型号数据库”）",
                        variable=self.var_supplement, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").grid(row=4, column=0, sticky="w", pady=3)

        tip = tk.Label(self, bg=C_BG, fg=C_MUTED, justify="left", font=(FONT_UI, 9),
                       text="提示：导出的是核对用的汇总工作簿，可直接用于内部核价。")
        tip.grid(row=2, column=0, columnspan=3, sticky="w", padx=14, pady=(0, 6))

        bar = tk.Frame(self, bg=C_BG)
        bar.grid(row=3, column=0, columnspan=3, sticky="e", padx=12, pady=(4, 12))
        # 按钮位置：开始导出在左，取消在右
        ttk.Button(bar, text="取消", command=self.destroy, width=10,
                   style="Cancel.TButton").pack(side="right", padx=(14, 0))
        ttk.Button(bar, text="开始导出", command=self._ok, width=14,
                   style="Primary.TButton").pack(side="right")

        self.grab_set()
        self._center_on(master)

    def _center_on(self, master):
        self.update_idletasks()
        x = master.winfo_rootx() + (master.winfo_width() - self.winfo_width()) // 2
        y = master.winfo_rooty() + 120
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _browse(self):
        d = filedialog.askdirectory(title="选择输出目录", initialdir=self.var_dir.get() or BASE_DIR)
        if d:
            self.var_dir.set(d)

    def _ok(self):
        out = self.var_dir.get().strip()
        if not out:
            messagebox.showwarning("提示", "请先选择输出目录。", parent=self)
            return
        if not (self.var_summary.get() or self.var_supplement.get()):
            messagebox.showwarning("提示", "请至少选择一项导出内容。", parent=self)
            return
        self.result = {
            "out_dir": out,
            "summary": self.var_summary.get(),
            "with_prices": self.var_sum_prices.get(),
            "per_file_summary": self.var_per_file.get(),
            "supplement": self.var_supplement.get(),
            "formulas": self.var_formula.get(),
        }
        self.destroy()


# --------------------------------------------------------------------------------------
# 主程序
# --------------------------------------------------------------------------------------

class AssistantApp(tk.Tk):

    def __init__(self) -> None:
        super().__init__()
        self.cfg = load_config()
        self.db = core.ModelDatabase()
        self.rows: List[core.QuoteRow] = []
        self.index: Dict[str, core.NameInfo] = {}
        self.name_uid: Dict[str, str] = {}   # 物料名称 → treeview iid
        self.row_uid: Dict[int, str] = {}    # 行序号 → treeview iid
        self.imported_files: List[str] = []
        self.file_mtimes: Dict[str, float] = {}
        self.current_name: Optional[str] = None
        self._sort_state: Dict[str, bool] = {}
        self._row_sort: Dict[str, bool] = {}
        self._name_sort: Optional[Tuple[str, bool]] = None
        self.manual_map: Dict[str, Dict[str, str]] = {}   # “仅本次应用”的型号（不写映射库）
        # 价格调整参数（红本价 → 出厂价 → 报价）
        self.cost_pct = float(self.cfg.get("cost_pct") or 0.0)
        self.cost_delta = float(self.cfg.get("cost_delta") or 0.0)
        self.quote_pct = float(self.cfg.get("quote_pct") or 0.0)          # 报价铜
        self.quote_delta = float(self.cfg.get("quote_delta") or 0.0)
        self.quote_pct_al = float(self.cfg.get("quote_pct_al") or 0.0)    # 报价铝
        self.quote_delta_al = float(self.cfg.get("quote_delta_al") or 0.0)
        self._price_meta: Dict[str, object] = {}
        self.price_entries: List[object] = []      # 红本价格库（导入或保存的）
        self.price_source = ""
        self.col_filters: Dict[str, set] = {}     # 明细页的列筛选（Excel 式）
        self._col_titles: Dict[str, str] = {}
        self._editor = None                       # 正在编辑的单元格输入框

        self.title(APP_TITLE)
        try:
            _ico = os.path.join(BASE_DIR, "app.ico")
            if os.path.exists(_ico):
                self.iconbitmap(_ico)
        except Exception:
            pass
        self.geometry("1420x880")
        self.minsize(1120, 700)
        self.configure(bg=C_BG)
        self._init_style()
        self._build_menu()
        self._build_toolbar()
        self._load_saved_prices()
        self._build_tabs()
        self._build_statusbar()
        self._bind_shortcuts()

        self.after(120, self._startup)

    # ---------------- 外观 ----------------

    def _init_style(self):
        try:  # Windows 高 DPI 下避免字体模糊
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
        style = ttk.Style(self)
        try:
            style.theme_use("clam")          # clam 才能自定义颜色，做成扁平现代风
        except Exception:
            pass
        style.configure(".", font=(FONT_UI, 9), background=C_BG, foreground=C_TEXT)
        style.configure("TFrame", background=C_BG)
        style.configure("Card.TFrame", background=C_CARD)
        style.configure("TLabel", background=C_BG, foreground=C_TEXT)
        style.configure("Muted.TLabel", background=C_CARD, foreground=C_MUTED)
        style.configure("Card.TLabel", background=C_CARD, foreground=C_TEXT)

        # 普通按钮：白底细边框
        style.configure("TButton", padding=(12, 7), background=C_CARD,
                        foreground=C_TEXT, bordercolor="#D1D5DB", relief="flat",
                        focusthickness=0, font=(FONT_UI, 10))
        style.map("TButton",
                  background=[("active", "#F3F4F6"), ("pressed", "#E5E7EB")],
                  bordercolor=[("active", "#D1D5DB")])

        # 分类彩色按钮（白字，按下变深）
        def _color_btn(name, bg, hover):
            style.configure(name, padding=(16, 8), background=bg, foreground="#FFFFFF",
                            bordercolor=bg, relief="flat", font=(FONT_UI, 10, "bold"))
            style.map(name, background=[("active", hover), ("pressed", hover)],
                      foreground=[("active", "#FFFFFF"), ("pressed", "#FFFFFF")],
                      bordercolor=[("active", hover), ("pressed", hover)],
                      relief=[("pressed", "flat")])

        _color_btn("Blue.TButton", "#2563EB", "#1D4ED8")     # 导入红本价格
        _color_btn("Amber.TButton", "#D97706", "#B45309")    # 出厂价调整
        _color_btn("Copper.TButton", "#B45309", "#92400E")   # 报价铜
        _color_btn("Silver.TButton", "#64748B", "#475569")   # 报价铝
        _color_btn("Green.TButton", "#059669", "#047857")    # 保存税率
        _color_btn("Indigo.TButton", "#4F46E5", "#4338CA")   # 更换数据库
        _color_btn("Teal.TButton", "#0891B2", "#0E7490")     # 导入文件夹
        _color_btn("Red.TButton", "#DC2626", "#B91C1C")      # 清空
        # 取消：淡黄底 + 深棕字
        style.configure("Cancel.TButton", padding=(16, 8), background="#FDE68A",
                        foreground="#92400E", bordercolor="#FCD34D", relief="flat",
                        font=(FONT_UI, 10, "bold"))
        style.map("Cancel.TButton",
                  background=[("active", "#FCD34D"), ("pressed", "#FBBF24")],
                  foreground=[("active", "#78350F"), ("pressed", "#78350F")],
                  bordercolor=[("active", "#FBBF24"), ("pressed", "#FBBF24")])
        _color_btn("Purple.TButton", "#7C3AED", "#6D28D9")   # 保存红本价格

        # 小号彩色按钮（底部确认区 / 套价区用，避免太宽）
        def _color_btn_small(name, bg, hover):
            style.configure(name, padding=(10, 5), background=bg, foreground="#FFFFFF",
                            bordercolor=bg, relief="flat", font=(FONT_UI, 9, "bold"))
            style.map(name, background=[("active", hover), ("pressed", hover)],
                      foreground=[("active", "#FFFFFF"), ("pressed", "#FFFFFF")],
                      bordercolor=[("active", hover), ("pressed", hover)],
                      relief=[("pressed", "flat")])

        _color_btn_small("SmallBlue.TButton", "#2563EB", "#1D4ED8")
        _color_btn_small("SmallGreen.TButton", "#059669", "#047857")
        _color_btn_small("SmallRed.TButton", "#DC2626", "#B91C1C")
        _color_btn_small("SmallTeal.TButton", "#0891B2", "#0E7490")
        _color_btn_small("SmallIndigo.TButton", "#4F46E5", "#4338CA")

        # 主按钮：蓝底白字
        style.configure("Primary.TButton", padding=(16, 8), background=C_PRIMARY,
                        foreground="#FFFFFF", bordercolor=C_PRIMARY, relief="flat",
                        font=(FONT_UI, 10, "bold"))
        style.map("Primary.TButton",
                  background=[("active", C_PRIMARY_DK), ("pressed", C_PRIMARY_DK)],
                  foreground=[("active", "#FFFFFF")])
        style.configure("Big.TButton", padding=(16, 8), font=(FONT_UI, 10, "bold"))

        style.configure("TEntry", fieldbackground=C_CARD, bordercolor=C_BORDER,
                        lightcolor=C_BORDER, darkcolor=C_BORDER, padding=4)
        style.configure("TCheckbutton", background=C_CARD, foreground=C_TEXT)

        # 表格
        style.configure("Treeview", rowheight=28, font=(FONT_UI, 9),
                        background=C_CARD, fieldbackground=C_CARD, foreground=C_TEXT,
                        borderwidth=0)
        style.configure("Treeview.Heading", font=(FONT_UI, 9, "bold"),
                        background=C_HEAD_BG, foreground=C_HEAD_FG,
                        relief="flat", bordercolor=C_BORDER, padding=(6, 5))
        style.map("Treeview.Heading", background=[("active", "#E8ECF3")])
        style.map("Treeview",
                  background=[("selected", C_ROW_SEL)],
                  foreground=[("selected", C_TEXT)])

        # 标签页
        style.configure("TNotebook", background=C_CARD, borderwidth=0, tabmargins=(8, 6, 8, 0))
        style.configure("TNotebook.Tab", font=(FONT_UI, 10), padding=(18, 8),
                        background=C_BG, foreground=C_MUTED, borderwidth=0)
        style.map("TNotebook.Tab",
                  background=[("selected", C_PRIMARY), ("active", C_PRIMARY_LT)],
                  foreground=[("selected", "#FFFFFF"), ("active", C_TEXT)],
                  font=[("selected", (FONT_UI, 11, "bold"))],
                  padding=[("selected", (20, 10))],
                  expand=[("selected", (0, 2, 0, 0))])
        style.configure("Status.TLabel", background=C_CARD, foreground=C_MUTED)

    # ---------------- 菜单 ----------------

    def _build_menu(self):
        menubar = tk.Menu(self)

        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="一键导入报价清单…", command=self.import_files, accelerator="Ctrl+O")
        m_file.add_command(label="导入整个文件夹…", command=self.import_folder, accelerator="Ctrl+Shift+O")
        m_file.add_separator()
        m_file.add_command(label="导入红本价格（江南报价单）…", command=self.import_redbook_prices,
                           accelerator="Ctrl+P")
        m_file.add_command(label="出厂价（红本价 → 出厂价）…", command=self.adjust_cost_price)
        m_file.add_command(label="铜（出厂价 → 铜电缆报价）…",
                           command=lambda: self.adjust_quote_price("cu"))
        m_file.add_command(label="铝（出厂价 → 铝电缆报价）…",
                           command=lambda: self.adjust_quote_price("al"))
        m_file.add_command(label="清空红本价格（换一份红本用）…", command=self.clear_redbook_price)
        m_file.add_command(label="清空已填价格", command=self.clear_all_prices)
        m_file.add_separator()
        m_file.add_command(label="一键导出…", command=self.export_all, accelerator="Ctrl+S")
        m_file.add_separator()
        m_file.add_command(label="退出", command=self.destroy)
        menubar.add_cascade(label="文件", menu=m_file)

        m_db = tk.Menu(menubar, tearoff=0)
        m_db.add_command(label="选择型号数据库（国网型号 转 江南型号.xlsx）…", command=self.choose_db)
        m_db.add_separator()
        m_db.add_command(label="导出用户映射库…", command=self.export_user_map)
        m_db.add_command(label="导入用户映射库…", command=self.import_user_map)
        m_db.add_command(label="清空用户映射库…", command=self.clear_user_map)
        menubar.add_cascade(label="映射库", menu=m_db)

        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="使用说明", command=self.show_help)
        m_help.add_command(label="关于", command=self.show_about)
        menubar.add_cascade(label="帮助", menu=m_help)

        self.config(menu=menubar)

    def _bind_shortcuts(self):
        self.bind_all("<Control-o>", lambda e: self.import_files())
        self.bind_all("<Control-O>", lambda e: self.import_folder())
        self.bind_all("<Control-s>", lambda e: self.export_all())
        self.bind_all("<Control-p>", lambda e: self.import_redbook_prices())

    # ---------------- 顶部工具条 ----------------

    def _build_toolbar(self):
        # ---- 顶部标题栏（白底 + 蓝色方块 logo）----
        outer = tk.Frame(self, bg=C_CARD, height=86)
        outer.pack(side="top", fill="x")
        outer.pack_propagate(False)
        tk.Frame(outer, bg=C_BORDER, height=1).pack(side="bottom", fill="x")

        logo = tk.Frame(outer, bg=C_PRIMARY, width=34, height=34)
        logo.pack(side="left", padx=(18, 12), pady=26)
        logo.pack_propagate(False)
        tk.Label(logo, text="电", bg=C_PRIMARY, fg="white",
                 font=(FONT_UI, 14, "bold")).pack(expand=True)

        titles = tk.Frame(outer, bg=C_CARD)
        titles.pack(side="left", pady=(14, 12))
        tk.Label(titles, text="电缆型号转换助手", bg=C_CARD, fg=C_TEXT,
                 font=(FONT_UI, 14, "bold")).pack(anchor="w")
        sub = tk.Label(titles, text="国网报价清单  →  国网型号 / 电子红本型号（江南型号）",
                       bg=C_CARD, fg="#475569", font=(FONT_UI, 11), anchor="w")
        sub.pack(anchor="w", pady=(4, 0), fill="x")

        right = tk.Frame(outer, bg=C_CARD)
        right.pack(side="right", padx=16)
        ttk.Button(right, text="② 一键导出", style="Primary.TButton",
                   command=self.export_all).pack(side="right", padx=(10, 0))
        ttk.Button(right, text="① 一键导入", style="Primary.TButton",
                   command=self.import_files).pack(side="right")
        self.lbl_adjust = tk.Label(right, text="", bg=C_CARD, fg=C_PRIMARY,
                                   font=(FONT_UI, 10, "bold"), anchor="e", justify="right")
        self.lbl_adjust.pack(side="right", padx=(0, 18))

        # ---- 第一行：型号数据库 ----
        bar = tk.Frame(self, bg=C_CARD)
        bar.pack(side="top", fill="x")
        tk.Frame(bar, bg=C_BORDER, height=1).pack(side="bottom", fill="x")

        self.lbl_db = tk.Label(bar, text="型号数据库：未加载", bg=C_CARD, fg=C_TEXT,
                               font=(FONT_UI, 9), anchor="w")
        self.lbl_db.pack(side="left", padx=(18, 10), pady=10)
        ttk.Button(bar, text="导入数据库", width=12, style="Indigo.TButton",
                   command=self.choose_db).pack(side="left", pady=8)
        ttk.Button(bar, text="导入文件夹", width=11, style="Teal.TButton",
                   command=self.import_folder).pack(side="right", padx=(0, 18), pady=8)
        ttk.Button(bar, text="清空", width=8, style="Red.TButton",
                   command=self.clear_all).pack(side="right", padx=(0, 10), pady=8)

        # ---- 第二行：红本价格与调价 ----
        bar2 = tk.Frame(self, bg=C_CARD)
        bar2.pack(side="top", fill="x")
        tk.Frame(bar2, bg=C_BORDER, height=1).pack(side="bottom", fill="x")

        inner = tk.Frame(bar2, bg=C_CARD)
        inner.pack(fill="x")
        self.lbl_price = tk.Label(inner, text="红本价格：未导入", bg=C_CARD, fg=C_MUTED,
                                  font=(FONT_UI, 9), anchor="w")
        self.lbl_price.pack(side="left", padx=(18, 8), pady=8)
        ttk.Button(inner, text="导入红本价格…", width=14, style="Blue.TButton",
                   command=self.import_redbook_prices).pack(side="left", pady=8)
        ttk.Button(inner, text="保存红本价格", width=12, style="Purple.TButton",
                   command=self.save_redbook_prices).pack(side="left", padx=(8, 0), pady=8)
        ttk.Button(inner, text="清空红本", width=10, style="Red.TButton",
                   command=self.clear_redbook_price).pack(side="left", padx=(8, 0), pady=8)
        ttk.Button(inner, text="出厂价", width=8, style="Amber.TButton",
                   command=self.adjust_cost_price).pack(side="left", padx=(8, 0), pady=8)
        ttk.Button(inner, text="铜", width=6, style="Copper.TButton",
                   command=lambda: self.adjust_quote_price("cu")).pack(side="left", padx=(8, 0), pady=8)
        ttk.Button(inner, text="铝", width=6, style="Silver.TButton",
                   command=lambda: self.adjust_quote_price("al")).pack(side="left", padx=(8, 0), pady=8)
        ttk.Button(inner, text="保存税率", width=10, style="Green.TButton",
                   command=self.save_global_tax).pack(side="right", padx=(4, 16))
        self.var_tax_global = tk.StringVar(value=core.fmt_num(self.cfg.get("default_tax", 13.0)))
        ttk.Entry(inner, textvariable=self.var_tax_global, width=6).pack(side="right", padx=(2, 2))
        tk.Label(inner, text="税率%", bg=C_CARD, fg=C_TEXT,
                 font=(FONT_UI, 9)).pack(side="right", padx=(10, 2))


    # ---------------- 标签页 ----------------

    def _build_tabs(self):
        self.nb = ttk.Notebook(self)
        self.nb.pack(side="top", fill="both", expand=True, padx=8, pady=(6, 0))
        self.tab_names = tk.Frame(self.nb, bg=C_BG)
        self.tab_rows = tk.Frame(self.nb, bg=C_BG)
        self.nb.add(self.tab_names, text="  1. 物料对照（按名称）  ")
        self.nb.add(self.tab_rows, text="  2. 报价明细（按包 / 数量）  ")
        self._build_tab_names()
        self._build_tab_rows()

    # ---- 标签页 1：物料名称对照 ----

    def _build_tab_names(self):
        top = tk.Frame(self.tab_names, bg=C_BG)
        top.pack(side="top", fill="x", padx=6, pady=(6, 2))

        tk.Label(top, text="筛选：", bg=C_BG, font=(FONT_UI, 9)).pack(side="left")
        self.var_filter = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_filter, width=28)
        ent.pack(side="left")
        ent.bind("<KeyRelease>", lambda e: self.refresh_names())
        self.var_only_unmatched = tk.BooleanVar(value=False)
        tk.Checkbutton(top, text="只看未匹配", variable=self.var_only_unmatched,
                        command=self.refresh_names, bg=C_BG, activebackground=C_BG, selectcolor=C_CARD, anchor="w").pack(side="left", padx=10)
        self.lbl_name_stat = tk.Label(top, text="", bg=C_BG, fg=C_MUTED,
                                      font=(FONT_UI, 9))
        self.lbl_name_stat.pack(side="left", padx=8)

        tk.Label(top, text="双击“物料名称”可在下方确认型号；确认后同名称的所有包自动套用。",
                 bg=C_BG, fg=C_MUTED, font=(FONT_UI, 9)).pack(side="right", padx=6)

        cols = [
            ("no", "序号", 56, "center"),
            ("name", "物料名称（国网型号）", 640, "w"),
            ("hb", "电子红本型号（江南型号）", 200, "w"),
            ("cnt", "出现行数", 70, "center"),
            ("qty", "数量合计", 90, "e"),
            ("src", "涉及省份", 110, "w"),
            ("st", "匹配状态", 80, "center"),
        ]
        wrap = tk.Frame(self.tab_names, bg=C_BG)
        wrap.pack(side="top", fill="both", expand=True, padx=6, pady=2)
        self.tv_names = ttk.Treeview(wrap, columns=[c[0] for c in cols], show="headings",
                                     selectmode="browse", height=14)
        for key, title, width, anchor in cols:
            self.tv_names.heading(key, text=title, command=lambda k=key: self._sort_names(k))
            self.tv_names.column(key, width=width, anchor=anchor, stretch=(key == "name"))
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tv_names.yview)
        hs = ttk.Scrollbar(wrap, orient="horizontal", command=self.tv_names.xview)
        self.tv_names.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tv_names.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="we")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        self.tv_names.tag_configure(TAG_UNMATCHED, background="#FFD9D9", foreground="#8B0000")
        self.tv_names.tag_configure(TAG_MANUAL, background="#FFF2CC", foreground="#7F6000")
        self.tv_names.tag_configure(TAG_MISMATCH, foreground="#C00000")
        self.tv_names.bind("<<TreeviewSelect>>", self.on_name_select)

        # 下方：候选 + 人工确认
        bottom = tk.Frame(self.tab_names, bg=C_BG)
        bottom.pack(side="bottom", fill="x", padx=6, pady=(4, 6))
        bottom.columnconfigure(0, weight=3)
        bottom.columnconfigure(1, weight=2)

        cand_box = tk.LabelFrame(bottom, text=" 候选型号（按规格一致度排序，双击即可套用） ",
                                 bg=C_BG, fg=C_TEXT, font=(FONT_UI, 9, "bold"))
        cand_box.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        ccols = [("score", "相似度", 60, "center"),
                 ("gw", "国网型号（候选）", 300, "w"),
                 ("hb", "电子红本型号", 180, "w")]
        self.tv_cand = ttk.Treeview(cand_box, columns=[c[0] for c in ccols], show="headings",
                                    selectmode="browse", height=5)
        for key, title, width, anchor in ccols:
            self.tv_cand.heading(key, text=title)
            self.tv_cand.column(key, width=width, anchor=anchor, stretch=(key == "gw"))
        cvs = ttk.Scrollbar(cand_box, orient="vertical", command=self.tv_cand.yview)
        self.tv_cand.configure(yscrollcommand=cvs.set)
        self.tv_cand.grid(row=0, column=0, sticky="nsew")
        cvs.grid(row=0, column=1, sticky="ns")
        cand_box.rowconfigure(0, weight=1)
        cand_box.columnconfigure(0, weight=1)
        self.tv_cand.bind("<Double-1>", self.apply_candidate)
        self.tv_cand.bind("<<TreeviewSelect>>", self.prefill_candidate)

        edit_box = tk.LabelFrame(bottom, text=" 人工确认型号 ",
                                 bg=C_BG, fg=C_TEXT, font=(FONT_UI, 9, "bold"))
        edit_box.grid(row=0, column=1, sticky="nsew")
        edit_box.columnconfigure(1, weight=1)

        tk.Label(edit_box, text="物料名称", bg=C_BG, font=(FONT_UI, 9)).grid(
            row=0, column=0, sticky="w", padx=6, pady=(6, 2))
        self.var_cur_name = tk.StringVar()
        ttk.Entry(edit_box, textvariable=self.var_cur_name, state="readonly").grid(
            row=0, column=1, columnspan=3, sticky="we", padx=6, pady=(6, 2))

        tk.Label(edit_box, text="国网型号", bg=C_BG, font=(FONT_UI, 9)).grid(
            row=1, column=0, sticky="w", padx=6, pady=2)
        self.var_gw = tk.StringVar()
        ttk.Entry(edit_box, textvariable=self.var_gw).grid(
            row=1, column=1, columnspan=3, sticky="we", padx=6, pady=2)

        tk.Label(edit_box, text="电子红本型号", bg=C_BG, font=(FONT_UI, 9)).grid(
            row=2, column=0, sticky="w", padx=6, pady=2)
        self.var_hb = tk.StringVar()
        ttk.Entry(edit_box, textvariable=self.var_hb).grid(
            row=2, column=1, columnspan=3, sticky="we", padx=6, pady=2)

        btns = tk.Frame(edit_box, bg=C_BG)
        btns.grid(row=3, column=0, columnspan=4, sticky="we", padx=6, pady=(6, 8))
        ttk.Button(btns, text="确认并记住", style="SmallBlue.TButton",
                   command=lambda: self.confirm_current(remember=True),
                   width=11).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="仅本次应用", style="SmallGreen.TButton",
                   command=lambda: self.confirm_current(remember=False),
                   width=10).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="取消该记录", style="SmallRed.TButton",
                   command=self.forget_current,
                   width=10).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="复制国网型号", style="SmallTeal.TButton",
                   command=self.copy_gw, width=11).pack(side="left")

        # 底部确认区优先占位：窗口再小也留在版面里，表格自适应剩余高度
        bottom.pack_forget()
        wrap.pack_forget()
        bottom.pack(side="bottom", fill="x", padx=6, pady=(4, 6))
        wrap.pack(side="top", fill="both", expand=True, padx=6, pady=2)

    # ---- 标签页 2：报价明细 ----

    def _build_tab_rows(self):
        top = tk.Frame(self.tab_rows, bg=C_BG)
        top.pack(side="top", fill="x", padx=6, pady=(6, 2))
        tk.Label(top, text="筛选：", bg=C_BG, font=(FONT_UI, 9)).pack(side="left")
        self.var_filter2 = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.var_filter2, width=28)
        ent.pack(side="left")
        ent.bind("<KeyRelease>", lambda e: self.refresh_rows())
        tk.Label(top, text="（可按包号、物料名称、型号筛选）", bg=C_BG, fg=C_MUTED,
                 font=(FONT_UI, 9)).pack(side="left", padx=6)
        self.lbl_row_stat = tk.Label(top, text="", bg=C_BG, fg=C_MUTED, font=(FONT_UI, 9))
        self.lbl_row_stat.pack(side="right", padx=6)

        cols = [
            ("no", "序号", 42, "center"),
            ("prov", "省份", 44, "center"),
            ("pkg", "包号", 56, "center"),
            ("code", "分包编号", 64, "center"),
            ("src", "清单类别", 76, "w"),
            ("spec", "技术规范书ID", 92, "w"),
            ("name", "物料名称（国网型号）", 300, "w"),
            ("hb", "电子红本型号（江南型号）", 132, "w"),
            ("unit", "单位", 40, "center"),
            ("qty", "数量", 56, "e"),
            ("cost", "红本价(万元)", 78, "e"),
            ("price", "未含税单价(万元)", 90, "e"),
            ("tax", "税率%", 42, "center"),
            ("amt", "含税合价(万元)", 82, "e"),
            ("inc", "含税单价(万元)", 82, "e"),
            ("st", "状态", 54, "center"),
        ]
        wrap = tk.Frame(self.tab_rows, bg=C_BG)
        wrap.pack(side="top", fill="both", expand=True, padx=6, pady=2)
        self.tv_rows = ttk.Treeview(wrap, columns=[c[0] for c in cols], show="headings",
                                    selectmode="extended", height=16)
        for key, title, width, anchor in cols:
            self._col_titles[key] = title
            self.tv_rows.heading(key, text=title, command=lambda k=key: self._sort_rows(k))
            self.tv_rows.column(key, width=width, anchor=anchor, stretch=(key in ("name",)))
        self.tv_rows.bind("<Button-3>", self._row_header_menu)
        vs = ttk.Scrollbar(wrap, orient="vertical", command=self.tv_rows.yview)
        hs = ttk.Scrollbar(wrap, orient="horizontal", command=self.tv_rows.xview)
        self.tv_rows.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tv_rows.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="we")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        self.tv_rows.tag_configure(TAG_UNMATCHED, background="#FFD9D9", foreground="#8B0000")
        self.tv_rows.tag_configure(TAG_MANUAL, background="#FFF2CC", foreground="#7F6000")
        self.tv_rows.tag_configure(TAG_MISMATCH, foreground="#C00000")
        self.tv_rows.bind("<Double-1>", self.on_row_double_click)

        price_box = tk.LabelFrame(self.tab_rows, text=" 套价（填入未含税单价后套用到所选行，可多选） ",
                                  bg=C_BG, fg=C_TEXT, font=(FONT_UI, 9, "bold"))
        price_box.pack(side="bottom", fill="x", padx=6, pady=(4, 6))

        tk.Label(price_box, text="未含税单价(万元/单位)", bg=C_BG,
                 font=(FONT_UI, 9)).pack(side="left", padx=(8, 4), pady=8)
        self.var_price = tk.StringVar()
        e1 = ttk.Entry(price_box, textvariable=self.var_price, width=16)
        e1.pack(side="left")
        tk.Label(price_box, text="税率%", bg=C_BG, font=(FONT_UI, 9)).pack(side="left", padx=(12, 4))
        self.var_tax = tk.StringVar(value=str(self.cfg.get("default_tax", 13.0)))
        ttk.Entry(price_box, textvariable=self.var_tax, width=8).pack(side="left")
        ttk.Button(price_box, text="应用到所选行", width=12, style="SmallBlue.TButton",
                   command=self.apply_price_selected).pack(side="left", padx=(14, 6))
        ttk.Button(price_box, text="应用到相同物料", width=13, style="SmallIndigo.TButton",
                   command=self.apply_price_same_material).pack(side="left", padx=(0, 6))
        ttk.Button(price_box, text="清除所选单价", width=11, style="SmallRed.TButton",
                   command=self.clear_price_selected).pack(side="left")
        self.lbl_sel = tk.Label(price_box, text="", bg=C_BG, fg=C_MUTED, font=(FONT_UI, 9))
        self.lbl_sel.pack(side="right", padx=8)

        # 套价区优先占位：窗口再小也留在版面里
        price_box.pack_forget()
        wrap.pack_forget()
        price_box.pack(side="bottom", fill="x", padx=6, pady=(4, 6))
        wrap.pack(side="top", fill="both", expand=True, padx=6, pady=2)
        self.tv_rows.bind("<<TreeviewSelect>>", self.on_rows_select)

    # ---------------- 状态栏 ----------------

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=C_CARD, height=26)
        bar.pack(side="bottom", fill="x")
        bar.pack_propagate(False)
        self.status = tk.Label(bar, text="就绪", bg=C_CARD, fg=C_TEXT,
                               font=(FONT_UI, 9), anchor="w")
        self.status.pack(side="left", padx=10)
        self.lbl_map = tk.Label(bar, text="", bg=C_CARD, fg=C_MUTED, font=(FONT_UI, 9))
        self.lbl_map.pack(side="right", padx=10)

    def set_status(self, text: str):
        self.status.config(text=text)
        self.update_idletasks()

    def _busy(self, on: bool):
        self.config(cursor="watch" if on else "")
        self.update_idletasks()

    # ---------------- 启动 ----------------

    def _startup(self):
        db_path = str(self.cfg.get("db_path") or "")
        if not db_path or not os.path.exists(db_path):
            db_path = self._auto_find_db()
        if db_path and os.path.exists(db_path):
            self.load_db(db_path, silent=True)
        else:
            self.lbl_db.config(text="型号数据库：未加载 —— 请点击右侧“更换…”选择《国网型号 转 江南型号.xlsx》")
            self.set_status("请先加载型号数据库，再一键导入报价清单。")

    def _auto_find_db(self) -> str:
        candidates = []
        for key in ("last_import_dir", "last_export_dir"):
            d = str(self.cfg.get(key) or "")
            if d and os.path.isdir(d):
                candidates.append(d)
        candidates.append(BASE_DIR)
        for d in candidates:
            try:
                for name in os.listdir(d):
                    if name.lower().endswith((".xlsx", ".xlsm")) and "转" in name and "型号" in name:
                        return os.path.join(d, name)
            except Exception:
                continue
        return ""

    # ---------------- 映射库 ----------------

    def choose_db(self):
        init = os.path.dirname(str(self.cfg.get("db_path") or "")) or BASE_DIR
        path = filedialog.askopenfilename(
            title="选择型号数据库（国网型号 转 江南型号.xlsx）",
            initialdir=init, filetypes=[("Excel 工作簿", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if path:
            self.load_db(path)

    def load_db(self, path: str, silent: bool = False):
        self._busy(True)
        try:
            count = self.db.load(path)
            self.db.load_user_map(str(self.cfg.get("user_map_path") or USER_MAP_PATH))
        except Exception as exc:
            self._busy(False)
            if not silent:
                messagebox.showerror("型号数据库加载失败", f"{path}\n\n{exc}")
            return
        finally:
            self._busy(False)
        self.cfg["db_path"] = path
        save_config(self.cfg)
        short = os.path.basename(path)
        self.lbl_db.config(text=f"型号数据库：{short}　（{count:,} 条型号，用户映射库 {len(self.db.user_map):,} 条）")
        self.lbl_map.config(text=f"数据库：{path}")
        if self.rows:
            self.rematch()
        self.set_status(f"型号数据库已加载：{count:,} 条型号记录。")

    def rematch(self):
        if not self.db.loaded:
            return
        self._busy(True)
        try:
            self.index = core.build_name_index(self.rows, self.db)
            # 回放“仅本次应用”的人工指定
            for name, info in self.index.items():
                manual = self.manual_map.get(core.normalize_name(name))
                if manual and not info.matched:
                    info.guowang = manual["guowang"]
                    info.hongben = manual["hongben"]
                    info.status = core.STATUS_MANUAL
            core.apply_index(self.rows, self.index)
        finally:
            self._busy(False)
        self.refresh_names()
        self.refresh_rows()
        self._report_stats()

    def _report_stats(self):
        total = len(self.index)
        unmatched = sum(1 for i in self.index.values() if not i.matched)
        rows_total = len(self.rows)
        rows_un = sum(1 for r in self.rows if not r.matched)
        n_mis = sum(1 for i in self.index.values() if i.mismatch)
        rows_mis = sum(1 for r in self.rows if r.letters_mismatch)
        n_spec = sum(1 for i in self.index.values() if i.spec_mismatch)
        rows_spec = sum(1 for r in self.rows if r.spec_mismatch)
        self.lbl_name_stat.config(
            text=(f"共 {total} 种物料名称，未匹配 {unmatched} 种　|　{rows_total} 行明细，"
                  f"未匹配 {rows_un} 行" + (f"，字母不一致 {rows_mis} 行" if rows_mis else "")
                  + (f"，规格变化 {rows_spec} 行" if rows_spec else "") + "（红字）"))
        self.lbl_row_stat.config(text=f"{rows_total} 行 / {len({r.source_name for r in self.rows})} 个清单")
        if total:
            extra0 = []
            if unmatched:
                extra0.append(f"未匹配 {unmatched}")
            if n_mis:
                extra0.append(f"字母不一致 {n_mis}")
            if n_spec:
                extra0.append(f"规格变化 {n_spec}")
            extra1 = []
            if rows_un:
                extra1.append(f"未匹配 {rows_un} 行")
            if rows_mis:
                extra1.append(f"字母不一致 {rows_mis} 行")
            if rows_spec:
                extra1.append(f"规格变化 {rows_spec} 行")
            self.nb.tab(0, text="  1. 物料对照（按名称）  " + ("· " + " · ".join(extra0) + "  " if extra0 else ""))
            self.nb.tab(1, text="  2. 报价明细（按包 / 数量）  " + ("· " + " · ".join(extra1) + "  " if extra1 else ""))
        self.lbl_map.config(text=f"数据库：{str(self.cfg.get('db_path') or '未加载')}")

    # ---------------- 一键导入 ----------------

    def import_files(self):
        init = str(self.cfg.get("last_import_dir") or BASE_DIR)
        paths = filedialog.askopenfilenames(
            title="选择国网报价清单（可多选）",
            initialdir=init,
            filetypes=[("Excel 报价清单", "*.xlsx *.xlsm"), ("所有文件", "*.*")])
        if paths:
            self.cfg["last_import_dir"] = os.path.dirname(paths[0])
            save_config(self.cfg)
            self.import_paths(list(paths))

    def import_folder(self):
        init = str(self.cfg.get("last_import_dir") or BASE_DIR)
        folder = filedialog.askdirectory(title="选择存放报价清单的文件夹", initialdir=init)
        if not folder:
            return
        self.cfg["last_import_dir"] = folder
        save_config(self.cfg)
        paths = core.iter_quote_files(folder)      # 含子文件夹（如“架空”目录）
        if not paths:
            messagebox.showinfo("提示", "该文件夹下没有找到 .xlsx 报价清单。")
            return
        self.import_paths(paths)

    def import_paths(self, paths: List[str]):
        if not self.db.loaded:
            if not messagebox.askyesno("提示", "尚未加载型号数据库，是否现在选择《国网型号 转 江南型号.xlsx》？"):
                return
            self.choose_db()
            if not self.db.loaded:
                return
        self._busy(True)
        self.set_status("正在读取报价清单…")
        errors: List[str] = []
        originally = {r.source_path for r in self.rows}
        existing = set(originally)
        new_rows: List[core.QuoteRow] = []
        refreshed: List[str] = []
        added: List[str] = []
        dup_files: List[str] = []
        skipped = 0
        # 已导入文件的“内容指纹”：同名/同内容的副本只算一次，避免出现两遍包号
        known_hashes: Dict[str, str] = dict(getattr(self, "_file_hashes", {}) or {})
        imported_hashes = {known_hashes[p] for p in existing if known_hashes.get(p)}
        try:
            for p in paths:
                p = os.path.abspath(p)
                try:
                    mtime = os.path.getmtime(p)
                except OSError:
                    mtime = 0.0
                if p in existing:
                    if abs(self.file_mtimes.get(p, -1) - mtime) < 1e-6:
                        skipped += 1          # 同一文件、内容未变 → 忽略
                        continue
                    # 文件在导入后被修改过 → 用最新内容替换该清单
                    self.rows = [r for r in self.rows if r.source_path != p]
                    existing.discard(p)
                    refreshed.append(os.path.basename(p))
                digest = self._file_digest(p)
                if digest and digest in imported_hashes:
                    dup_files.append(os.path.basename(p))
                    skipped += 1
                    continue                  # 和已导入的某个文件内容完全相同 → 跳过
                try:
                    got = core.read_quote_workbook(p)
                except core.QuoteReadError as exc:
                    errors.append(str(exc))
                    continue
                if not got:
                    errors.append(f"{os.path.basename(p)}：未识别到报价行（请确认是国网 2.0 报价清单）")
                    continue
                new_rows.extend(got)
                existing.add(p)
                self.file_mtimes[p] = mtime
                if digest:
                    known_hashes[p] = digest
                    imported_hashes.add(digest)
                if p not in originally:
                    added.append(p)
                if p not in self.imported_files:
                    self.imported_files.append(p)
        finally:
            self._busy(False)
        self._file_hashes = known_hashes

        if new_rows or refreshed:
            self.rows.extend(new_rows)
            # 安全网：同一份清单（同名/同内容）被导入两次时，按行签名去重
            self.rows, removed_dup = self._dedupe_rows(self.rows)
            for i, row in enumerate(self.rows, start=1):
                row.uid = i
            self.rematch()
            if self.price_entries:
                self._apply_saved_prices(quiet=True)
            msg = f"导入完成：新增 {len(added)} 个清单、{len(new_rows)} 行明细。"
            if refreshed:
                msg += f"　已更新 {len(refreshed)} 个改动过的清单。"
            if skipped:
                msg += f"　忽略 {skipped} 个未变化的重复文件。"
            if dup_files:
                msg += f"　跳过 {len(dup_files)} 个内容相同的副本。"
            if removed_dup:
                msg += f"　去掉重复行 {removed_dup} 行。"
            self.set_status(msg)
        else:
            self.set_status("没有新增数据。" + (f"（{skipped} 个文件此前已导入且未变化）" if skipped else ""))

    @staticmethod
    def _file_digest(path: str) -> str:
        """文件内容摘要，用来识别“同一份清单的两个副本”。"""
        try:
            import hashlib
            h = hashlib.md5()
            with open(path, "rb") as fh:
                for chunk in iter(lambda: fh.read(1 << 20), b""):
                    h.update(chunk)
            return h.hexdigest()
        except Exception:
            return ""

    @staticmethod
    def _dedupe_rows(rows: List[core.QuoteRow]) -> Tuple[List[core.QuoteRow], int]:
        """按（清单名 + 包号 + 分包编号 + 物料名称 + 数量 + 行号）去掉重复行。"""
        seen = set()
        out: List[core.QuoteRow] = []
        removed = 0
        for r in rows:
            sig = (r.source_name, r.package_name, r.package_code, r.material_name,
                   r.values.get("数量", ""), r.values.get("网省采购申请行号", ""))
            if sig in seen:
                removed += 1
                continue
            seen.add(sig)
            out.append(r)
        return out, removed

        if errors:
            messagebox.showwarning("部分文件未导入", "\n".join(errors[:12]) +
                                   ("\n…" if len(errors) > 12 else ""))

    def clear_all(self):
        if self.rows and not messagebox.askyesno("确认", "确定清空已导入的报价明细吗？（不影响用户映射库）"):
            return
        self.rows = []
        self.index = {}
        self.imported_files = []
        self.file_mtimes = {}
        self._price_meta = {}
        self.tv_names.delete(*self.tv_names.get_children())
        self.tv_rows.delete(*self.tv_rows.get_children())
        self.tv_cand.delete(*self.tv_cand.get_children())
        self.var_cur_name.set("")
        self.var_gw.set("")
        self.var_hb.set("")
        self.current_name = None
        self.lbl_name_stat.config(text="")
        self.lbl_row_stat.config(text="")
        self.nb.tab(0, text="  1. 物料对照（按名称）  ")
        self.nb.tab(1, text="  2. 报价明细（按包 / 数量）  ")
        if hasattr(self, "lbl_price"):
            if self.price_entries:
                self.lbl_price.config(
                    text=f"红本价格：已保存 {self.price_source}（{len(self.price_entries)} 条，未套用）")
            else:
                self.lbl_price.config(text="红本价格：未导入")
        self.set_status("已清空清单（红本价格库保留）。" if self.price_entries else "已清空。")

    # ---------------- 红本价格（江南报价单） ----------------

    # ---- 红本价格库：保存后在“清空清单”时仍保留，新导入自动套用 ----

    def _load_saved_prices(self):
        try:
            if not os.path.exists(PRICE_LIB_PATH):
                return
            with open(PRICE_LIB_PATH, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            entries = []
            for d in data.get("entries", []):
                entries.append(core.PriceEntry(
                    model=d.get("model", ""), spec=d.get("spec", ""),
                    voltage=d.get("voltage", ""), unit=d.get("unit", ""),
                    price=d.get("price"), excel_row=d.get("excel_row", 0),
                    key=d.get("key", ""), key_loose=d.get("key_loose", ""),
                    price_in_wan=bool(d.get("price_in_wan")),
                    price_taxed=bool(d.get("price_taxed"))))
            self.price_entries = entries
            self.price_source = str(data.get("source") or "红本价格.json")
            if hasattr(self, "lbl_price"):
                self.lbl_price.config(
                    text=f"红本价格：已保存 {self.price_source}（{len(entries)} 条，未套用）")
            if self.rows:
                self._apply_saved_prices(quiet=True)
        except Exception:
            self.price_entries = []

    def _apply_saved_prices(self, quiet: bool = False) -> int:
        """把价格库套用到当前清单上。"""
        if not self.price_entries or not self.rows:
            return 0
        tax = float(self.cfg.get("default_tax") or 13.0)
        stat = core.apply_price_entries(
            self.rows, self.price_entries, default_tax=tax,
            cost_pct=self.cost_pct, cost_delta=self.cost_delta,
            quote_pct=self.quote_pct, quote_delta=self.quote_delta,
            quote_pct_al=self.quote_pct_al, quote_delta_al=self.quote_delta_al)
        self.refresh_rows()
        self._report_stats()
        self.lbl_price.config(text=self._price_label_text(
            self.price_source, stat["matched_names"], stat["matched_rows"]))
        if not quiet:
            self.set_status(f"已套用价格库：{stat['matched_rows']} 行，未匹配 {stat['unmatched_rows']} 行。")
        return stat["matched_rows"]

    def save_redbook_prices(self):
        """把当前红本价格保存成 红本价格.json（清空清单后仍保留）。"""
        if not self.price_entries:
            messagebox.showinfo("提示", "还没有红本价格。请先点「导入红本价格…」。")
            return
        data = {
            "version": 1,
            "saved": time.strftime("%Y-%m-%d %H:%M:%S"),
            "source": self.price_source or "",
            "entries": [{
                "model": e.model, "spec": e.spec, "voltage": e.voltage, "unit": e.unit,
                "price": e.price, "excel_row": e.excel_row, "key": e.key,
                "key_loose": e.key_loose, "price_in_wan": e.price_in_wan,
                "price_taxed": e.price_taxed,
            } for e in self.price_entries],
        }
        try:
            tmp = PRICE_LIB_PATH + ".tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(data, fh, ensure_ascii=False, indent=1)
            os.replace(tmp, PRICE_LIB_PATH)
        except Exception as exc:
            messagebox.showerror("保存失败", f"红本价格保存失败：{exc}")
            return
        self.set_status(f"红本价格已保存（{len(self.price_entries)} 条）。之后清空清单也不会丢，重新导入会自动套用。")
        self.lbl_price.config(text=self._price_label_text())
        messagebox.showinfo(
            "红本价格已保存",
            f"已保存 {len(self.price_entries)} 条红本价格到：\n{PRICE_LIB_PATH}\n\n"
            "· 点「清空」只清空清单，红本价格会保留；\n"
            "· 重新导入清单时会自动套用这些价格；\n"
            "· 想彻底清掉价格，用菜单 文件 → 清空已填价格。")

    def clear_redbook_price(self):
        """单独清空红本价格（价格库 + 行上的红本价），方便换一份红本重新导入。

        只动价格：清单、型号匹配、用户映射库都不受影响。
        """
        has_lib = bool(self.price_entries) or os.path.exists(PRICE_LIB_PATH)
        has_row = any(r.base_price is not None for r in self.rows)
        if not (has_lib or has_row):
            messagebox.showinfo("提示", "当前没有红本价格。")
            return
        if not messagebox.askyesno(
                "清空红本价格",
                "确定清空红本价格吗？\n\n"
                "· 只清除红本价格（含已保存的价格库）；\n"
                "· 清单、型号对应关系不受影响；\n"
                "· 清空后可以导入另一份红本价格表。"):
            return
        self.price_entries = []
        self.price_source = ""
        self._price_meta = {}
        try:
            if os.path.exists(PRICE_LIB_PATH):
                os.remove(PRICE_LIB_PATH)
        except Exception:
            pass
        n = 0
        for row in self.rows:
            if row.base_price is not None:
                row.base_price = None
                row.cost_price = None
                row.price = None
                row.price_inc = None
                n += 1
        if self.rows:
            self.refresh_rows()
            self._report_stats()
        self.lbl_price.config(text="红本价格：未导入")
        self.set_status(f"已清空红本价格（{n} 行），可以导入新的红本价格表。")

    def import_redbook_prices(self):
        """导入红本单价表，按“电子红本型号（江南型号）”自动匹配单价。"""
        if not self.rows:
            messagebox.showinfo("提示", "请先“① 一键导入”报价清单，再导入红本价格。")
            return
        init = str(self.cfg.get("last_price_dir") or self.cfg.get("last_import_dir") or BASE_DIR)
        path = filedialog.askopenfilename(
            title="选择红本单价表（江南报价单，.xls / .xlsx）",
            initialdir=init,
            filetypes=[("Excel 报价单", "*.xls *.xlsx *.xlsm"), ("所有文件", "*.*")])
        if not path:
            return
        self.price_source = os.path.basename(path)
        self.cfg["last_price_dir"] = os.path.dirname(path)
        self.cfg["last_price_file"] = path
        save_config(self.cfg)

        self._busy(True)
        self.set_status("正在读取红本价格…")
        try:
            info = core.read_price_workbook(path)
        except Exception as exc:
            self._busy(False)
            messagebox.showerror("红本价格读取失败",
                                 f"{os.path.basename(path)}\n\n{exc}\n\n"
                                 "如果是 .xls 格式读不出来，请在 Excel 里“另存为 .xlsx”后再导入。")
            self.set_status("红本价格读取失败。")
            return
        finally:
            self._busy(False)

        self.price_entries = list(info["entries"])
        tax = float(self.cfg.get("default_tax") or 13.0)
        stat = core.apply_price_entries(
            self.rows, info["entries"], default_tax=tax,
            cost_pct=self.cost_pct, cost_delta=self.cost_delta,
            quote_pct=self.quote_pct, quote_delta=self.quote_delta,
            quote_pct_al=self.quote_pct_al, quote_delta_al=self.quote_delta_al)
        self.refresh_rows()
        self._report_stats()
        self.lbl_price.config(text=self._price_label_text(os.path.basename(path),
                                                          stat['matched_names'],
                                                          stat['matched_rows']))
        self.set_status(f"红本价格已套用：{stat['matched_rows']} 行，未匹配 {stat['unmatched_rows']} 行。")
        self._show_price_result(path, info, stat, tax)

    def _show_price_result(self, path, info, stat, tax):
        win = tk.Toplevel(self)
        win.title("红本价格导入结果")
        win.configure(bg="white")
        win.transient(self)
        lines = [
            f"价格表：{os.path.basename(path)}",
            f"　　单位：{info.get('unit') or '未标注'}　条目数：{len(info.get('entries') or [])}　表头行：第 {info['header_row']} 行",
            "",
            f"匹配成功：{stat['matched_names']} 种物料 / {stat['matched_rows']} 行",
            (f"　其中参考价：{stat.get('reference_rows', 0)} 行"
             f"（价格表里没有完全一致的型号，按去掉阻燃/耐火代号后最接近的型号套用）"
             if stat.get("reference_rows") else ""),
            f"未匹配　：{len(stat['unmatched_names'])} 种物料 / {stat['unmatched_rows']} 行",
            "",
            ("单价换算：价格表单价已是“万元”，直接作为红本价（若是含税价会按税率折回）；"
             if info.get("price_in_wan")
             else "单价换算：价格表里的“单价(元)” ÷ 10000 = 红本价（万元）；")
            + f"税率按 {core.fmt_num(tax)}% 填入。",
            f"价格链：红本价 {self._fmt_adjust(self.cost_pct, self.cost_delta)} → 出厂价 "
            f"{self._fmt_adjust(self.quote_pct, self.quote_delta)} → 未含税单价（导出用最终单价）",
            "",
        ]
        if stat.get("reference_names"):
            lines.append("")
            lines.append("参考价明细（这些型号价格表里没有完全一致的，请核对）：")
            for i, item in enumerate(stat["reference_names"]):
                if i >= 10:
                    lines.append(f"　…… 还有 {len(stat['reference_names']) - 10} 条")
                    break
                lines.append(f"　· {item}")
        if stat["unmatched_names"]:
            lines.append("未匹配的物料（多半是型号还没在“物料对照”页确认，确认后重新导入价格即可）：")
            for i, (name, cnt) in enumerate(sorted(stat["unmatched_names"].items(),
                                                   key=lambda kv: -kv[1])):
                if i >= 12:
                    lines.append(f"　…… 还有 {len(stat['unmatched_names']) - 12} 种")
                    break
                lines.append(f"　· {name}（{cnt} 行）")
        text = "\n".join(lines)
        txt = tk.Text(win, wrap="word", font=(FONT_UI, 10), bg="white", relief="flat",
                      padx=14, pady=12, height=16, width=76)
        txt.insert("1.0", text)
        txt.config(state="disabled")
        txt.pack(fill="both", expand=True)
        bar = tk.Frame(win, bg="white")
        bar.pack(fill="x", pady=(0, 10), padx=12)
        ttk.Button(bar, text="知道了", command=win.destroy, width=12,
                   style="Primary.TButton").pack(side="right")
        win.update_idletasks()
        win.geometry(f"+{self.winfo_rootx() + 220}+{self.winfo_rooty() + 140}")

    def save_global_tax(self):
        """保存全局税率：写入配置，并按新税率重算所有已填价格的行。"""
        raw = (self.var_tax_global.get() or "").strip().replace("%", "").replace("％", "")
        try:
            val = float(raw)
        except ValueError:
            messagebox.showwarning("提示", "税率请填数字，例如 13 或 9。")
            return
        if val < 0 or val > 100:
            messagebox.showwarning("提示", "税率应在 0～100 之间（单位 %）。")
            return
        self.cfg["default_tax"] = val
        save_config(self.cfg)
        self.var_tax_global.set(core.fmt_num(val))
        if hasattr(self, "var_tax"):
            self.var_tax.set(core.fmt_num(val))
        n = 0
        for row in self.rows:
            if row.base_price is not None:
                qp, qd = core._quote_params_for(row, self.quote_pct, self.quote_delta,
                                                self.quote_pct_al, self.quote_delta_al)
                cost, untaxed, inc = core.price_adjust_chain(
                    row.base_price, val, self.cost_pct, self.cost_delta, qp, qd)
                row.cost_price, row.price, row.price_inc = cost, untaxed, inc
                row.tax_rate = val
                n += 1
            elif row.price is not None:
                row.tax_rate = val
                row.price_inc = core.mul6(row.price, 1 + val / 100.0)
                n += 1
        self.refresh_rows()
        self._report_stats()
        self.set_status(f"税率已保存为 {core.fmt_num(val)}%，已按新税率重算 {n} 行。")

    def clear_all_prices(self):
        if not self.rows:
            return
        n = core.clear_prices(self.rows)
        self._price_meta = {}
        self.refresh_rows()
        self._report_stats()
        self.lbl_price.config(text="红本价格：未导入")
        self.set_status(f"已清空 {n} 行的单价。")

    # ---------------- 出厂价调整 / 报价 ----------------

    @staticmethod
    def _fmt_adjust(pct: float, delta: float) -> str:
        parts = []
        if pct:
            parts.append(f"{pct:+.2f}%")
        if delta:
            parts.append(f"{delta:+.4f}万")
        return " ".join(parts) or "0"

    def _cost_of(self, base: float) -> float:
        """红本价（含税）→ 出厂价（未含税）。"""
        cost, _untaxed, _inc = core.price_adjust_chain(
            base, 13.0, self.cost_pct, self.cost_delta)
        return cost

    def _price_of(self, base: float) -> float:
        """红本价（含税）→ 未含税单价。"""
        _cost, untaxed, _inc = core.price_adjust_chain(
            base, 13.0, self.cost_pct, self.cost_delta, self.quote_pct, self.quote_delta)
        return untaxed

    def _price_label_text(self, file_name: str = "", names: int = 0, rows: int = 0) -> str:
        meta = getattr(self, "_price_meta", None) or {}
        if file_name:
            meta = {"file": file_name, "names": names, "rows": rows}
            self._price_meta = meta
        adj = []
        if self.cost_pct or self.cost_delta:
            adj.append("出厂价 " + self._fmt_adjust(self.cost_pct, self.cost_delta))
        if self.quote_pct or self.quote_delta:
            adj.append("铜 " + self._fmt_adjust(self.quote_pct, self.quote_delta))
        if self.quote_pct_al or self.quote_delta_al:
            adj.append("铝 " + self._fmt_adjust(self.quote_pct_al, self.quote_delta_al))
        if hasattr(self, "lbl_adjust"):
            self.lbl_adjust.config(text="　｜　".join(adj))
        if not meta.get("file"):
            return "红本价格：未导入"
        return f"红本价格：{meta['file']}（{meta['names']} 种 / {meta['rows']} 行）"

    def _save_adjust(self):
        self.cfg["cost_pct"] = self.cost_pct
        self.cfg["cost_delta"] = self.cost_delta
        self.cfg["quote_pct"] = self.quote_pct
        self.cfg["quote_delta"] = self.quote_delta
        self.cfg["quote_pct_al"] = self.quote_pct_al
        self.cfg["quote_delta_al"] = self.quote_delta_al
        save_config(self.cfg)

    def _apply_adjustments(self, quiet: bool = False):
        stat = core.apply_price_adjust(
            self.rows, cost_pct=self.cost_pct, cost_delta=self.cost_delta,
            quote_pct=self.quote_pct, quote_delta=self.quote_delta,
            quote_pct_al=self.quote_pct_al, quote_delta_al=self.quote_delta_al)
        self.refresh_rows()
        self._report_stats()
        self.lbl_price.config(text=self._price_label_text())
        if not quiet:
            self.set_status(
                f"已重算 {stat['rows']} 行：出厂价 = 红本 {self._fmt_adjust(self.cost_pct, self.cost_delta)}"
                f"，报价 = 出厂价 {self._fmt_adjust(self.quote_pct, self.quote_delta)}。")

    def adjust_cost_price(self):
        if not any(r.base_price is not None for r in self.rows):
            messagebox.showinfo("提示", "请先「导入红本价格…」，再做出厂价调整。")
            return
        sample = next((r.base_price for r in self.rows if r.base_price), 10.0)
        dlg = PriceAdjustDialog(
            self, "出厂价调整（红本价 → 出厂价）",
            "在红本价格基础上调整，得到出厂价：正数上浮、负数下调；先按比例，再加减金额。",
            self.cost_pct, self.cost_delta, sample,
            after_chain=lambda base, pct, delta: (
                base, max(base * (1 + pct / 100.0) + delta, 0.0)))
        self.wait_window(dlg)
        if dlg.result is None:
            return
        self.cost_pct, self.cost_delta = dlg.result
        self._save_adjust()
        self._apply_adjustments()

    def adjust_quote_price(self, side: str = "cu"):
        """side='cu' 调铜电缆报价，side='al' 调铝电缆报价。"""
        if not any(r.base_price is not None for r in self.rows):
            messagebox.showinfo("提示", "请先「导入红本价格…」，再调报价。")
            return
        is_al = side == "al"
        label = "铝" if is_al else "铜"
        sample = next((r.base_price for r in self.rows
                       if r.base_price and (core.row_conductor(r) == "铝") == is_al), None)
        if sample is None:
            sample = next((r.base_price for r in self.rows if r.base_price), 10.0)
        cur_pct = self.quote_pct_al if is_al else self.quote_pct
        cur_delta = self.quote_delta_al if is_al else self.quote_delta
        dlg = PriceAdjustDialog(
            self, f"报价{label}（出厂价 → {label}电缆报价）",
            f"在出厂价基础上调整{label}电缆的报价：正数上浮、负数下降；先按比例，再加减金额。"
            "（出厂价 = 红本价经过上一步“出厂价调整”后的价格）",
            cur_pct, cur_delta, sample,
            after_chain=lambda base, pct, delta: (
                self._cost_of(base),
                max(self._cost_of(base) * (1 + pct / 100.0) + delta, 0.0)))
        self.wait_window(dlg)
        if dlg.result is None:
            return
        if is_al:
            self.quote_pct_al, self.quote_delta_al = dlg.result
        else:
            self.quote_pct, self.quote_delta = dlg.result
        self._save_adjust()
        self._apply_adjustments()

    # ---------------- 视图刷新 ----------------

    def _autofit_columns(self, tree, bounds, sample: int = 250):
        """按表头 + 样例行内容自动设置列宽；总宽超过窗口时按比例收缩。"""
        try:
            f = tkfont.Font(family=FONT_UI, size=9)
            fb = tkfont.Font(family=FONT_UI, size=9, weight="bold")
            kids = tree.get_children()[:sample]
            widths = {}
            for col in tree["columns"]:
                lo, hi = bounds.get(col, (50, 600))
                width = fb.measure(tree.heading(col, "text") or "") + 26
                for iid in kids:
                    txt = tree.set(iid, col)
                    if txt not in (None, ""):
                        width = max(width, f.measure(str(txt)) + 16)
                widths[col] = max(lo, min(hi, width))

            avail = tree.winfo_width() - 6
            if avail < 200:      # 窗口还没布局好时按窗口宽度估算
                try:
                    avail = tree.winfo_toplevel().winfo_width() - 80
                except Exception:
                    avail = 0
            total = sum(widths.values())
            if avail > 80 and total > avail:
                slack = {c: max(0, widths[c] - bounds.get(c, (50, 600))[0]) for c in widths}
                total_slack = sum(slack.values())
                need = total - avail
                if total_slack > 0:
                    for c in widths:
                        widths[c] = int(widths[c] - need * slack[c] / total_slack)
            for col, w in widths.items():
                tree.column(col, width=w)
        except Exception:
            pass

    def refresh_names(self):
        for iid in self.tv_names.get_children():
            self.tv_names.delete(iid)
        self.name_uid.clear()
        if not self.index:
            return
        kw = self.var_filter.get().strip().lower()
        only_un = self.var_only_unmatched.get()
        items = list(self.index.items())
        if self._name_sort:
            key, reverse = self._name_sort
            fn = {
                "name": lambda kv: kv[0],
                "gw": lambda kv: kv[1].guowang or "zzz",
                "hb": lambda kv: kv[1].hongben or "zzz",
                "cnt": lambda kv: kv[1].count,
                "qty": lambda kv: kv[1].quantity,
                "src": lambda kv: kv[1].sources,
                "st": lambda kv: kv[1].status,
            }.get(key)
            if fn:
                items.sort(key=fn, reverse=reverse)
        else:
            items.sort(key=lambda kv: (kv[1].matched, -kv[1].count, kv[0]))
        n = 0
        for name, info in items:
            if only_un and info.matched:
                continue
            if kw:
                blob = f"{name} {info.guowang} {info.hongben}".lower()
                if kw not in blob:
                    continue
            n += 1
            iid = f"n{n}"
            tags = ()
            if not info.matched:
                tags = (TAG_UNMATCHED,)
            elif info.mismatch or info.spec_mismatch:
                tags = (TAG_MISMATCH,)   # 型号字母不一致 / 规格数字变化 → 红字
            elif info.status in (core.STATUS_MANUAL, core.STATUS_USER):
                tags = (TAG_MANUAL,)
            self.tv_names.insert("", "end", iid=iid, tags=tags, values=(
                n, name, info.hongben or "",
                info.count, core.fmt_num(info.quantity) if info.quantity else 0,
                info.sources, info.status))
            self.name_uid[name] = iid

        self._autofit_columns(self.tv_names, {
            "no": (44, 80), "name": (170, 620), "hb": (90, 330),
            "cnt": (60, 120), "qty": (70, 140), "src": (90, 220), "st": (60, 120),
        }, sample=200)

    def refresh_rows(self):
        tv = self.tv_rows
        keep = set()
        for iid in tv.selection():
            vals = tv.item(iid, "values")
            if vals:
                keep.add(int(vals[0]))
        for iid in tv.get_children():
            tv.delete(iid)
        self.row_uid.clear()
        kw = self.var_filter2.get().strip().lower()
        n = 0
        restore = []
        for row in self.rows:
            if kw:
                blob = " ".join([row.source_name, row.province, row.package_name,
                                 row.package_code, row.values.get("技术规范书ID", ""), row.material_name, row.guowang,
                                 row.hongben]).lower()
                if kw not in blob:
                    continue
            if not self._row_passes_filters(row):
                continue
            n += 1
            iid = f"r{n}"
            tags = ()
            if not row.matched:
                tags = (TAG_UNMATCHED,)
            elif row.letters_mismatch or row.spec_mismatch:
                tags = (TAG_MISMATCH,)   # 型号字母不一致 / 规格数字变化 → 红字
            elif row.status in (core.STATUS_MANUAL, core.STATUS_USER):
                tags = (TAG_MANUAL,)
            price = row.price
            if price is None:
                raw = row.values.get("未含税单价(万)", "")
                price = core.to_number(raw)
            tv.insert("", "end", iid=iid, tags=tags, values=(
                row.uid, row.province, row.package_name, row.package_code,
                row.category or row.source_name,
                row.values.get("技术规范书ID", ""),
                row.material_name, row.hongben,
                row.unit, core.fmt_num(row.quantity) if row.quantity is not None else "",
                core.fmt_num(row.base_price, 6) if row.base_price else "",
                core.fmt_num(price, 6) if price else "",
                core.fmt_num(row.tax_rate) if row.tax_rate is not None else "",
                core.fmt_num(row.amount_inc_tax, 6) if row.amount_inc_tax else "",
                core.fmt_num(row.price_inc_tax, 6) if row.price_inc_tax else "",
                row.status))
            self.row_uid[row.uid] = iid
            if row.uid in keep:
                restore.append(iid)
        if restore:
            tv.selection_set(restore)
        shown = len(tv.get_children())
        extra = ""
        if self.col_filters:
            extra = f"（已筛选：{'、'.join(self.col_filters)}）"
        self.lbl_row_stat.config(
            text=f"{shown} 行{extra} / 共 {len(self.rows)} 行、{len({r.source_name for r in self.rows})} 个清单")
        self._autofit_columns(tv, {
            "no": (40, 80), "prov": (40, 90), "pkg": (50, 110), "code": (56, 150),
            "src": (70, 150), "spec": (80, 190), "name": (120, 560), "hb": (90, 340),
            "unit": (34, 70), "qty": (46, 100), "cost": (66, 130), "price": (76, 150),
            "tax": (38, 70), "amt": (70, 140), "inc": (70, 140), "st": (48, 100),
        }, sample=200)

    # ---------------- 明细页：列筛选（Excel 式） ----------------

    COLUMN_FILTER_KEYS = {
        "prov": lambda r: r.province or "",
        "pkg": lambda r: r.package_name or "",
        "code": lambda r: r.package_code or "",
        "src": lambda r: r.category or r.source_name,
        "spec": lambda r: r.values.get("技术规范书ID", ""),
        "name": lambda r: r.material_name,
        "hb": lambda r: r.hongben or "",
        "unit": lambda r: r.unit or "",
        "st": lambda r: r.status or "",
        "gw": lambda r: r.guowang or "",
    }

    def _row_passes_filters(self, row: core.QuoteRow) -> bool:
        if getattr(self, "_only_flagged", False):
            if not (row.letters_mismatch or row.spec_mismatch):
                return False
        for key, allowed in self.col_filters.items():
            fn = self.COLUMN_FILTER_KEYS.get(key)
            if fn is None:
                continue
            if fn(row) not in allowed:
                return False
        return True

    def _row_header_menu(self, event):
        col = self.tv_rows.identify_column(event.x)
        if not col:
            return
        try:
            idx = int(col.lstrip("#")) - 1
        except ValueError:
            return
        keys = list(self._col_titles.keys())
        if idx < 0 or idx >= len(keys):
            return
        key = keys[idx]
        title = self._col_titles.get(key, key)
        menu = tk.Menu(self, tearoff=0)
        if key in self.COLUMN_FILTER_KEYS:
            menu.add_command(label=f"按「{title}」筛选…",
                             command=lambda: self.open_column_filter(key))
            if key in self.col_filters:
                menu.add_command(label=f"清除「{title}」的筛选",
                                 command=lambda k=key: self.clear_column_filter(k))
        menu.add_command(label="清除全部筛选", command=self.clear_all_filters,
                         state=("normal" if self.col_filters else "disabled"))
        menu.add_separator()
        menu.add_command(label="只看未匹配", command=self.filter_only_unmatched)
        menu.add_command(label="只看字母不一致 / 规格变化", command=self.filter_only_flagged)
        menu.tk_popup(event.x_root, event.y_root)

    def open_column_filter(self, key: str):
        fn = self.COLUMN_FILTER_KEYS.get(key)
        if fn is None:
            return
        title = self._col_titles.get(key, key)
        values = sorted({fn(r) for r in self.rows if fn(r) != ""})
        if not values:
            messagebox.showinfo("提示", f"「{title}」没有可选值。")
            return
        dlg = tk.Toplevel(self)
        dlg.title(f"筛选：{title}")
        dlg.transient(self)
        dlg.configure(bg=C_BG)
        dlg.resizable(False, False)
        tk.Label(dlg, text=f"勾选要显示的「{title}」（可多选）", bg=C_BG,
                 font=(FONT_UI, 10, "bold")).pack(anchor="w", padx=12, pady=(10, 4))
        var_kw = tk.StringVar()
        ent = ttk.Entry(dlg, textvariable=var_kw, width=32)
        ent.pack(anchor="w", padx=12)
        box = tk.Frame(dlg, bg=C_BG)
        box.pack(fill="both", expand=True, padx=12, pady=6)
        lb = tk.Listbox(box, selectmode="multiple", width=42, height=min(16, max(6, len(values))),
                        font=(FONT_UI, 9), activestyle="none")
        sb = ttk.Scrollbar(box, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        lb.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        shown = list(values)

        def refill(*_):
            kw = var_kw.get().strip().lower()
            lb.delete(0, "end")
            shown.clear()
            for v in values:
                if kw and kw not in str(v).lower():
                    continue
                shown.append(v)
                lb.insert("end", v)
            cur = self.col_filters.get(key)
            if cur is not None:
                for i, v in enumerate(shown):
                    if v in cur:
                        lb.selection_set(i)

        var_kw.trace_add("write", refill)
        refill()
        bar = tk.Frame(dlg, bg=C_BG)
        bar.pack(fill="x", padx=12, pady=(0, 10))

        def select_all():
            lb.selection_set(0, "end")

        def select_none():
            lb.selection_clear(0, "end")

        def ok():
            picked = {shown[i] for i in lb.curselection()}
            if not picked or len(picked) == len(values):
                self.col_filters.pop(key, None)
            else:
                self.col_filters[key] = picked
            dlg.destroy()
            self._apply_filter_titles()
            self.refresh_rows()

        def cancel():
            dlg.destroy()

        ttk.Button(bar, text="全选", width=7, command=select_all).pack(side="left")
        ttk.Button(bar, text="全不选", width=8, command=select_none).pack(side="left", padx=4)
        ttk.Button(bar, text="取消", width=10, style="Cancel.TButton",
                   command=cancel).pack(side="right")
        ttk.Button(bar, text="确定", width=10, command=ok).pack(side="right", padx=(0, 6))
        dlg.grab_set()
        ent.focus_set()

    def clear_column_filter(self, key: str):
        self.col_filters.pop(key, None)
        self._apply_filter_titles()
        self.refresh_rows()

    def clear_all_filters(self):
        self.col_filters.clear()
        self._only_flagged = False
        self._apply_filter_titles()
        self.refresh_rows()

    def filter_only_unmatched(self):
        self._only_flagged = False
        self.col_filters = {"st": {core.STATUS_NONE}}
        self._apply_filter_titles()
        self.refresh_rows()

    def filter_only_flagged(self):
        self.col_filters = {}
        self._only_flagged = True
        self._apply_filter_titles()
        self.refresh_rows()

    def _apply_filter_titles(self):
        for key, title in self._col_titles.items():
            mark = " ▼" if key in self.col_filters else ""
            try:
                self.tv_rows.heading(key, text=title + mark)
            except Exception:
                pass

    # ---------------- 明细页：双击编辑单元格 ----------------

    EDIT_FIELDS = {
        "prov": ("province", "str"),
        "pkg": ("values:分包名称", "str"),
        "code": ("values:分包编号", "str"),
        "src": ("category", "str"),
        "spec": ("values:技术规范书ID", "str"),
        "name": ("values:物料名称", "str"),
        "hb": ("hongben", "str"),
        "unit": ("values:单位", "str"),
        "qty": ("values:数量", "str"),
        "cost": ("base_price", "float"),
        "price": ("price", "float"),
        "tax": ("tax_rate", "float"),
    }

    def _row_by_uid(self, uid: int) -> Optional[core.QuoteRow]:
        for r in self.rows:
            if r.uid == uid:
                return r
        return None

    def _start_cell_edit(self, event, key: str, iid: str):
        if key not in self.EDIT_FIELDS:
            return False
        bbox = self.tv_rows.bbox(iid, key)
        if not bbox:
            return False
        x, y, w, h = bbox
        vals = self.tv_rows.item(iid, "values")
        try:
            uid = int(vals[0])
        except (ValueError, IndexError):
            return False
        row = self._row_by_uid(uid)
        if row is None:
            return False
        attr, kind = self.EDIT_FIELDS[key]
        if attr.startswith("values:"):
            cur = row.values.get(attr.split(":", 1)[1], "")
        else:
            val = getattr(row, attr, None)
            cur = "" if val is None else (core.fmt_num(val, 6) if kind == "float" else str(val))
        ent = ttk.Entry(self.tv_rows, font=(FONT_UI, 9))
        ent.insert(0, str(cur))
        ent.place(x=x, y=y, width=max(w, 80), height=h)
        ent.focus_set()
        ent.select_range(0, "end")
        state = {"done": False}

        def finish(commit: bool):
            if state["done"]:
                return
            state["done"] = True
            text = ent.get().strip()
            ent.destroy()
            self._editor = None
            if commit:
                self._commit_cell_edit(row, key, attr, kind, text)
            self.refresh_rows()

        ent.bind("<Return>", lambda e: finish(True))
        ent.bind("<Escape>", lambda e: finish(False))
        ent.bind("<FocusOut>", lambda e: finish(True))
        self._editor = ent
        return True

    def _commit_cell_edit(self, row: core.QuoteRow, key: str, attr: str, kind: str, text: str):
        if kind == "float":
            val = core.to_number(text)
            if attr == "price":
                row.price = val
                if val is not None:
                    row.price_inc = core.round6(val * (1 + (row.tax or 0) / 100.0))
                else:
                    row.price_inc = None
            elif attr == "base_price":
                row.base_price = val
                if val is not None:
                    qp, qd = core._quote_params_for(
                        row, self.quote_pct, self.quote_delta,
                        self.quote_pct_al, self.quote_delta_al)
                    cost, untaxed, inc = core.price_adjust_chain(
                        val, row.tax or 0.0, self.cost_pct, self.cost_delta, qp, qd)
                    row.cost_price = cost
                    row.price = untaxed
                    row.price_inc = inc
            elif attr == "tax_rate":
                row.tax_rate = val
                # 未含税单价为主：含税单价 = 未含税 ×(1+税率)
                if row.price is not None:
                    row.price_inc = core.mul6(row.price, 1 + (val or 0) / 100.0)
            self.set_status(f"已修改第 {row.uid} 行的数值。")
            return
        if text == "":
            text = ""
        if attr.startswith("values:"):
            row.values[attr.split(":", 1)[1]] = text
        else:
            setattr(row, attr, text)
        if key in ("name",):
            row.status = core.STATUS_MANUAL
        self.set_status(f"已修改第 {row.uid} 行的「{self._col_titles.get(key, key)}」。")



    def _sort_names(self, key: str):
        if not self.index:
            return
        reverse = self._sort_state.get(f"n{key}", False)
        self._sort_state[f"n{key}"] = not reverse
        self._name_sort = (key, reverse)
        self.refresh_names()

    def _sort_rows(self, key: str):
        if not self.rows:
            return
        reverse = self._row_sort.get(key, False)
        self._row_sort = {key: not reverse}
        mapping = {
            "prov": lambda r: (r.province, r.package_name),
            "src": lambda r: (r.category, r.province, r.package_name),
            "pkg": lambda r: (r.package_name, r.province),
            "code": lambda r: r.package_code,
            "name": lambda r: r.material_name,
            "gw": lambda r: r.guowang or "zzz",
            "hb": lambda r: r.hongben or "zzz",
            "qty": lambda r: r.quantity or 0,
            "price": lambda r: r.price or 0,
            "st": lambda r: r.status,
        }
        fn = mapping.get(key)
        if not fn:
            return
        self.rows.sort(key=fn, reverse=reverse)
        self.refresh_rows()

    # ---------------- 名称页交互 ----------------

    def on_name_select(self, _event=None):
        sel = self.tv_names.selection()
        if not sel:
            return
        iid = sel[0]
        name = None
        for nm, vid in self.name_uid.items():
            if vid == iid:
                name = nm
                break
        if name is None:
            return
        info = self.index.get(name)
        if info is None:
            return
        self.current_name = name
        self.var_cur_name.set(name)
        self.var_gw.set(info.guowang)
        self.var_hb.set(info.hongben)
        self.tv_cand.delete(*self.tv_cand.get_children())
        for c in info.candidates[:20]:
            self.tv_cand.insert("", "end", values=(
                f"{c['score'] * 100:.0f}%", c["guowang"], c["hongben"]))
        if not info.candidates:
            self.set_status(f"“{name}” 无推荐候选，可手动填写国网型号后点击“确认并记住”。")
        else:
            self.set_status(f"“{name}” 当前状态：{info.status}；双击下方候选可套用。")

    def prefill_candidate(self, _event=None):
        """单击候选 → 填入输入框（不立即生效，可先修改再确认）。"""
        sel = self.tv_cand.selection()
        if not sel:
            return
        vals = self.tv_cand.item(sel[0], "values")
        if len(vals) < 3:
            return
        self.var_gw.set(vals[1])
        self.var_hb.set(vals[2])

    def apply_candidate(self, _event=None):
        sel = self.tv_cand.selection()
        if not sel:
            return
        vals = self.tv_cand.item(sel[0], "values")
        if len(vals) < 3:
            return
        gw, hb = vals[1], vals[2]
        # 型号代号变了（如 ERF→YJV、YJY→YJV、ZB→ZC），必须二次确认，避免误套用
        name = self.current_name or ""
        mt_name, mt_gw = core.model_token(name), core.model_token(gw)
        if mt_name and mt_gw and mt_name != mt_gw:
            if not messagebox.askyesno(
                    "型号代号不一致，请确认",
                    f"物料名称的型号代号是「{mt_name}」，\n所选候选的型号代号是「{mt_gw}」：\n\n"
                    f"{gw}\n→ {hb}\n\n确认按这个型号套用吗？（会记入用户映射库）",
                    parent=self):
                return
        self.var_gw.set(gw)
        self.var_hb.set(hb)
        self.confirm_current(remember=True)

    def confirm_current(self, remember: bool = True):
        name = self.current_name or self.var_cur_name.get()
        if not name:
            messagebox.showinfo("提示", "请先在上方列表中选择一条物料名称。")
            return
        gw = self.var_gw.get().strip()
        hb = self.var_hb.get().strip()
        if not gw:
            messagebox.showwarning("提示", "请填写国网型号。")
            return
        if not hb:
            hb = self.db.hongben_for_guowang(gw)
            if not hb:
                if not messagebox.askyesno("确认", "该型号在型号数据库中查不到对应的电子红本型号，仍要保存吗？"):
                    return
                hb = ""
            self.var_hb.set(hb)
        core.confirm_name(self.index, name,
                          gw, hb, core.STATUS_MANUAL if not remember else core.STATUS_USER)
        if remember:
            self.db.remember(name, gw, hb)
            self.manual_map.pop(core.normalize_name(name), None)
            try:
                self.db.save_user_map()
            except Exception as exc:
                messagebox.showerror("保存失败", f"用户映射库写入失败：{exc}")
        else:
            self.manual_map[core.normalize_name(name)] = {"guowang": gw, "hongben": hb}
        core.apply_index(self.rows, self.index)
        self.refresh_names()
        self.refresh_rows()
        self._report_stats()
        # 选中保持
        iid = self.name_uid.get(name)
        if iid:
            self.tv_names.selection_set(iid)
            self.tv_names.see(iid)
        self.lbl_db.config(text=f"型号数据库：{os.path.basename(str(self.cfg.get('db_path') or ''))}"
                                f"　（{len(self.db.entries):,} 条型号，用户映射库 {len(self.db.user_map):,} 条）")
        self.set_status(f"已确认：{name} → {gw} / {hb or '（无电子红本型号）'}"
                        + ("　已记入用户映射库，下次自动匹配。" if remember else ""))

    def forget_current(self):
        name = self.current_name
        if not name:
            return
        if not messagebox.askyesno("确认", f"从用户映射库中删除“{name}”的记录，并重新按数据库匹配？"):
            return
        self.db.forget(name)
        self.manual_map.pop(core.normalize_name(name), None)
        try:
            self.db.save_user_map()
        except Exception:
            pass
        self.rematch()
        iid = self.name_uid.get(name)
        if iid:
            self.tv_names.selection_set(iid)
            self.tv_names.see(iid)
        self.set_status(f"已移除“{name}”的用户映射记录。")

    def copy_gw(self):
        gw = self.var_gw.get().strip()
        if gw:
            self.clipboard_clear()
            self.clipboard_append(gw)
            self.set_status("国网型号已复制到剪贴板。")

    # ---------------- 明细页交互 ----------------

    def _selected_rows(self) -> List[core.QuoteRow]:
        uids = []
        for iid in self.tv_rows.selection():
            vals = self.tv_rows.item(iid, "values")
            if vals:
                uids.append(int(vals[0]))
        by_uid = {r.uid: r for r in self.rows}
        return [by_uid[u] for u in uids if u in by_uid]

    def _parse_price(self) -> Optional[float]:
        raw = self.var_price.get().strip()
        if not raw:
            messagebox.showwarning("提示", "请填写未含税单价。")
            return None
        try:
            value = float(raw.replace(",", ""))
        except ValueError:
            messagebox.showwarning("提示", "未含税单价必须是数字，例如 0.0512（单位：万元）。")
            return None
        if value < 0:
            messagebox.showwarning("提示", "未含税单价不能为负数。")
            return None
        return value

    def _parse_tax(self) -> Tuple[Optional[float], bool]:
        """解析税率，返回（值, 是否合法）。留空表示不改动税率。"""
        raw = self.var_tax.get().strip().replace("%", "").replace("％", "")
        if not raw:
            return None, True
        try:
            value = float(raw)
        except ValueError:
            messagebox.showwarning("提示", "税率必须是数字，例如 13（表示 13%）。价格未套用。")
            return None, False
        if value < 0 or value > 100:
            messagebox.showwarning("提示", "税率应在 0～100 之间（单位 %）。价格未套用。")
            return None, False
        return value, True

    def on_rows_select(self, _event=None):
        rows = self._selected_rows()
        if not rows:
            self.lbl_sel.config(text="")
            return
        qty = sum(r.quantity or 0 for r in rows)
        self.lbl_sel.config(text=f"已选 {len(rows)} 行，数量合计 {core.fmt_num(qty)}")
        if len(rows) == 1 and rows[0].price is not None:
            self.var_price.set(core.fmt_num(rows[0].price, 6))

    def apply_price_selected(self):
        rows = self._selected_rows()
        if not rows:
            messagebox.showinfo("提示", "请先在明细表中选中要套价的行（可按住 Ctrl / Shift 多选）。")
            return
        price = self._parse_price()
        if price is None:
            return
        tax, ok = self._parse_tax()
        if not ok:
            return
        for r in rows:
            r.price = price
            if tax is not None:
                r.tax_rate = tax
            r.price_inc = round(price * (1 + (r.tax or 0) / 100.0), 6)
        self.refresh_rows()
        self.set_status(f"已为 {len(rows)} 行套用未含税单价 {core.fmt_num(price, 6)} 万，税率 "
                        f"{core.fmt_num(tax) if tax is not None else '—'}%。")

    def apply_price_same_material(self):
        rows = self._selected_rows()
        if not rows:
            messagebox.showinfo("提示", "请先选中一行作为样板，再点击“应用到相同物料”。")
            return
        price = self._parse_price()
        if price is None:
            return
        tax, ok = self._parse_tax()
        if not ok:
            return
        names = {r.material_name for r in rows}
        targets = [r for r in self.rows if r.material_name in names]
        for r in targets:
            r.price = price
            if tax is not None:
                r.tax_rate = tax
            r.price_inc = round(price * (1 + (r.tax or 0) / 100.0), 6)
        self.refresh_rows()
        self.set_status(f"已为 {len(names)} 种物料、共 {len(targets)} 行套用未含税单价 {core.fmt_num(price, 6)} 万。")

    def clear_price_selected(self):
        rows = self._selected_rows()
        if not rows:
            return
        for r in rows:
            r.price = None
            r.tax_rate = None
        self.refresh_rows()
        self.set_status(f"已清除 {len(rows)} 行的单价。")

    def on_row_double_click(self, event):
        """双击明细行：序号/物料名称列 → 跳到“物料对照”页定位；其它可编辑列 → 直接改单元格。"""
        iid = self.tv_rows.identify_row(event.y)
        if not iid:
            return
        col = self.tv_rows.identify_column(event.x)
        keys = list(self._col_titles.keys())
        try:
            key = keys[int(col.lstrip("#")) - 1]
        except (ValueError, IndexError):
            key = ""
        if key in ("name", "no", "st", "amt", "inc"):
            vals = self.tv_rows.item(iid, "values")
            if not vals:
                return
            name = vals[6]
            self.nb.select(0)
            nid = self.name_uid.get(name)
            if nid:
                self.tv_names.selection_set(nid)
                self.tv_names.see(nid)
                self.on_name_select()
            return
        if self._start_cell_edit(event, key, iid):
            return
        # 只读列：提示一下
        self.set_status(f"「{self._col_titles.get(key, key)}」是计算列，不能直接改。")

    # ---------------- 一键导出 ----------------

    def export_all(self):
        if not self.rows:
            messagebox.showinfo("提示", "还没有可导出的数据，请先点击“① 一键导入”。")
            return
        unmatched = sum(1 for i in self.index.values() if not i.matched)
        if unmatched:
            if not messagebox.askyesno(
                    "仍有未匹配型号",
                    f"还有 {unmatched} 种物料名称未匹配到型号，导出的对应行型号为空。\n"
                    f"是否继续导出？（建议先到“物料对照”页确认）"):
                return
        default_dir = str(self.cfg.get("last_export_dir") or "")
        if not default_dir:
            src_dir = os.path.dirname(self.rows[0].source_path)
            default_dir = os.path.join(src_dir, "转换输出_" + time.strftime("%Y%m%d_%H%M%S"))
        dlg = ExportDialog(self, default_dir, has_prices=any(r.price is not None for r in self.rows))
        self.wait_window(dlg)
        opts = dlg.result
        if not opts:
            return
        out_dir = str(opts["out_dir"])
        self.cfg["last_export_dir"] = out_dir
        save_config(self.cfg)

        # 进度窗
        prog = tk.Toplevel(self)
        prog.title("正在导出")
        prog.transient(self)
        prog.resizable(False, False)
        prog.configure(bg=C_BG)
        tk.Label(prog, text="正在生成文件，请稍候…", bg=C_BG,
                 font=(FONT_UI, 10)).pack(padx=24, pady=(16, 6))
        pb = ttk.Progressbar(prog, length=380, mode="determinate", maximum=100)
        pb.pack(padx=24, pady=6)
        lbl = tk.Label(prog, text="", bg=C_BG, fg=C_MUTED, font=(FONT_UI, 9))
        lbl.pack(padx=24, pady=(0, 16))
        prog.update_idletasks()
        prog.geometry(f"+{self.winfo_rootx() + 260}+{self.winfo_rooty() + 220}")

        produced: List[str] = []
        warnings: List[str] = []
        error = None
        try:
            os.makedirs(out_dir, exist_ok=True)
            if opts["summary"]:
                per_file = bool(opts.get("per_file_summary", True))
                lbl.config(text="生成报价汇总工作簿…")
                pb["value"] = 2
                prog.update()

                def on_sum(done, total, name):
                    pb["value"] = 2 + 48 * done / max(total, 1)
                    lbl.config(text=f"生成汇总 {done}/{total}：{name[:40]}")
                    prog.update()

                if per_file:
                    # 每个清单一个工作簿，文件名 = 物资名称-省份（如 1kV架空绝缘导线-重庆.xlsx）
                    produced.extend(core.export_summary_per_file(
                        self.rows, self.index, out_dir,
                        db_path=str(self.cfg.get("db_path") or ""),
                        with_prices=bool(opts.get("with_prices", False)),
                        cost_pct=self.cost_pct, cost_delta=self.cost_delta,
                        quote_pct=self.quote_pct, quote_delta=self.quote_delta,
                        quote_pct_al=self.quote_pct_al, quote_delta_al=self.quote_delta_al,
                        formulas=bool(opts.get("formulas", True)),
                        progress=on_sum))
                else:
                    lbl.config(text="生成报价汇总工作簿…")
                    prog.update()
                    produced.append(core.export_summary(
                        self.rows, self.index,
                        os.path.join(out_dir, f"报价汇总_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"),
                        db_path=str(self.cfg.get("db_path") or ""),
                        cost_pct=self.cost_pct, cost_delta=self.cost_delta,
                        quote_pct=self.quote_pct, quote_delta=self.quote_delta,
                        quote_pct_al=self.quote_pct_al, quote_delta_al=self.quote_delta_al,
                        formulas=bool(opts.get("formulas", True)),
                        with_prices=bool(opts.get("with_prices", False)),
                        scope="全部清单"))
            if opts.get("supplement"):
                lbl.config(text="生成型号补录清单…")
                prog.update()
                supp = core.export_db_supplement(
                    self.index, self.db, os.path.join(out_dir, "型号补录清单.xlsx"))
                if supp:
                    produced.append(supp)
            pb["value"] = 100
            prog.update()
        except Exception as exc:
            error = f"{exc}\n\n{traceback.format_exc(limit=3)}"
        finally:
            prog.destroy()

        if error:
            messagebox.showerror("导出失败", error)
            self.set_status("导出失败。")
            return
        self.set_status(f"导出完成：{len(produced)} 个文件 → {out_dir}")
        if warnings:
            messagebox.showwarning("导出完成，但有需要留意的地方",
                                   "\n".join(warnings[:8]) + ("\n…" if len(warnings) > 8 else ""))
        if messagebox.askyesno("导出完成",
                              f"已生成 {len(produced)} 个文件：\n{out_dir}\n\n是否打开输出文件夹？"):
            try:
                os.startfile(out_dir)  # type: ignore[attr-defined]
            except Exception:
                pass

    # ---------------- 用户映射库 ----------------

    def export_user_map(self):
        if not self.db.user_map:
            messagebox.showinfo("提示", "用户映射库还是空的。")
            return
        path = filedialog.asksaveasfilename(
            title="导出用户映射库", defaultextension=".json",
            initialfile="用户映射库_导出.json",
            filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"version": 1, "items": self.db.user_map}, fh,
                          ensure_ascii=False, indent=2)
            self.set_status(f"用户映射库已导出：{path}")
        except Exception as exc:
            messagebox.showerror("导出失败", str(exc))

    def import_user_map(self):
        path = filedialog.askopenfilename(title="导入用户映射库", filetypes=[("JSON", "*.json")])
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            items = data.get("items", data) if isinstance(data, dict) else {}
            added = 0
            for k, v in items.items():
                if isinstance(v, dict) and v.get("guowang"):
                    self.db.user_map[core.normalize_name(k)] = {
                        "name": str(v.get("name") or k),
                        "guowang": str(v["guowang"]).strip(),
                        "hongben": str(v.get("hongben") or "").strip(),
                        "ts": str(v.get("ts") or ""),
                    }
                    added += 1
            self.db.save_user_map()
            if self.rows:
                self.rematch()
            self.set_status(f"已合并 {added} 条用户映射记录。")
        except Exception as exc:
            messagebox.showerror("导入失败", str(exc))

    def clear_user_map(self):
        if not self.db.user_map:
            messagebox.showinfo("提示", "用户映射库已经是空的。")
            return
        if not messagebox.askyesno("确认", f"确定清空 {len(self.db.user_map)} 条用户映射记录吗？"):
            return
        self.db.user_map = {}
        self.db.save_user_map()
        if self.rows:
            self.rematch()
        self.set_status("用户映射库已清空。")

    # ---------------- 帮助 ----------------

    def show_help(self):
        text = (
            "使用步骤\n"
            "———————————————————————————\n"
            "1. 首次运行：点击右上角“更换…”，选择《国网型号 转 江南型号.xlsx》。\n"
            "   （工具会自动读取其中的“型号数据库”工作表，本机已记住路径，下次直接使用）\n\n"
            "2. ① 一键导入：选择一个或多个报价清单（如 1kV架空绝缘导线-河南_报价方式-单价_xxxx.xlsx），\n"
            "   也可以点“导入文件夹”一次导入全部省份清单。\n\n"
            "3. 自动转换：“物料对照”页按物料名称汇总，自动给出“国网型号 / 电子红本型号”。\n"
            "   · 红色行为“未匹配”，双击该行后在下方候选里双击选择，或手动填写型号，\n"
            "     点击“确认并记住”，同名称的所有包自动套用，并写入用户映射库，下次自动匹配。\n\n"
            "4. 红本价格（可选）：点“导入红本价格…”，选江南的红本报价单（.xls/.xlsx），\n"
            "   程序按江南型号自动匹配单价，元÷10000 填成万元；未匹配的会列出来。\n\n"
            "5. ② 一键导出：\n"
            "   · 报价汇总工作簿：每个清单一个 Excel，文件名=物资名称-省份（如 1kV架空绝缘导线-重庆.xlsx），\n"
            "     内含 报价明细（15 列核对版，含技术规范书ID）、按包汇总、型号汇总、未匹配清单；\n"
            "\n"
            "5. 型号核对：国网型号与电子红本型号的“英文字母型号”不一致时（如 国网 JKTRYJ → 江南 JKYJ），\n"
            "   （如 国网 150/95 4+1芯 → 江南 4*150+1*70，零线 95→70）；这两类都会整行标红，请核对后再报价。\n\n"
            "7. 套价（可选）：“报价明细”页可多选行，填未含税单价与税率后“应用到所选行”。\n"
            "   导出的汇总表默认不带价格（单价/税率/合价留空），可自己填写计算。\n\n"
            "小技巧\n"
            "———————————————————————————\n"
            "· Ctrl+O 导入、Ctrl+Shift+O 导入文件夹、Ctrl+S 导出；\n"
            "· 点击表头可排序；筛选框支持包号、物料名称、型号关键字；\n"
            "· 用户映射库保存在程序目录，可“导出/导入”给同事复用。\n"
        )
        win = tk.Toplevel(self)
        win.title("使用说明")
        win.configure(bg="white")
        txt = tk.Text(win, wrap="word", font=(FONT_UI, 10), bg="white", relief="flat",
                      padx=16, pady=12)
        txt.insert("1.0", text)
        txt.config(state="disabled")
        txt.pack(fill="both", expand=True)
        ttk.Button(win, text="知道了", command=win.destroy).pack(pady=(0, 10))
        win.geometry(f"760x620+{self.winfo_rootx() + 200}+{self.winfo_rooty() + 80}")

    def show_about(self):
        messagebox.showinfo(
            "关于",
            f"电缆型号转换助手 v{APP_VERSION}\n\n"
            "把国网 2.0 报价清单中的“物料名称”转换成\n"
            "“国网型号 + 电子红本型号（江南型号）”，\n"
            "保留包号与数量，一键导入、一键导出。\n\n"
            f"型号数据库：{self.cfg.get('db_path') or '未加载'}\n"
            f"用户映射库：{self.cfg.get('user_map_path')}")


# --------------------------------------------------------------------------------------
# 入口
# --------------------------------------------------------------------------------------

def _run_auto(argv: List[str]) -> int:
    """命令行批处理：python 电缆型号转换助手.pyw --auto <清单目录> <输出目录> [数据库]"""
    if len(argv) < 4:
        print("用法: --auto <清单目录> <输出目录> [型号数据库.xlsx]")
        return 2
    src, out = argv[2], argv[3]
    db_path = argv[4] if len(argv) > 4 else ""
    if not db_path:
        for name in os.listdir(src):
            if name.lower().endswith(".xlsx") and "转" in name and "型号" in name:
                db_path = os.path.join(src, name)
                break
    if not db_path or not os.path.exists(db_path):
        print("未找到型号数据库，请用第 3 个参数指定。")
        return 2
    info = core.batch_convert(src, out, db_path,
                              user_map_path=str(load_config().get("user_map_path") or USER_MAP_PATH),
                              write_prices=True, append_columns=True)
    log = os.path.join(out, "转换日志.txt")
    with open(log, "w", encoding="utf-8") as fh:
        for k, v in info.items():
            fh.write(f"{k}: {v}\n")
    print(json.dumps({k: str(v) for k, v in info.items()}, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    if len(sys.argv) > 1 and sys.argv[1] in ("--auto", "--batch", "-a"):
        return _run_auto(sys.argv)
    app = AssistantApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())













































