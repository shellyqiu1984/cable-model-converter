# -*- coding: utf-8 -*-
"""
converter_core.py —— 国网报价清单 → 江南型号（电子红本型号）转换核心

职责：
  1. 读取国网 2.0 报价清单（如 "1kV架空绝缘导线-河南_报价方式-单价_xxxx.xlsx"）；
  2. 依据《国网型号 转 江南型号.xlsx》中的“型号数据库”工作表，
     把 “物料名称” 匹配成 “国网型号 + 电子红本型号”；
  3. 保留包号（分包名称/分包编号）、数量、单位等报价所需信息；
  4. 导出汇总报价工作簿，或生成可回传的模板副本（价格回填）。

本模块不依赖 tkinter，可单独用于批处理（GUI 与命令行共用）。
"""

from __future__ import annotations

import difflib
import json
import os
import re
import shutil
import time
import unicodedata
from copy import copy
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------------------
# 常量
# --------------------------------------------------------------------------------------

STATUS_EXACT = "精确匹配"      # 型号数据库里逐字对上
STATUS_USER = "记录匹配"       # 命中“用户映射库”（此前人工确认过）
STATUS_MANUAL = "人工确认"     # 本次人工指定
STATUS_NONE = "未匹配"         # 需要人工处理

UNMATCHED_LABEL = "注意型号"    # 与《匹配表》中 IFERROR 的提示保持一致

# 报价清单列名别名（不同批次表头可能略有差异）
# 报价清单列名别名（不同批次表头可能略有差异）
HEADER_ALIASES: Dict[str, List[str]] = {
    "分包名称": ["分包名称", "包名称", "包号", "分包"],
    "物料名称": ["物料名称", "物料描述", "物料名称规格", "物料"],
    "网省采购申请行号": ["网省采购申请行号", "采购申请行号", "行号", "序号"],
    "分包编号": ["分包编号", "包号编号", "标包编号", "分标编号", "包编号"],
    "轮次": ["轮次"],
    "物料编码": ["物料编码", "物料代码"],
    "技术规范书ID": ["技术规范书ID", "技术规范书id", "技术规范ID", "技术规范书编号"],
    "项目单位": ["项目单位", "项目单位名称"],
    "工程项目名称": ["工程项目名称", "项目名称"],
    "附件名称": ["附件名称"],
    "单位": ["单位", "计量单位"],
    "扩展描述": ["扩展描述", "物料扩展描述"],
    "包限价(万)": ["包限价(万)", "包限价（万）", "包限价"],
    "行限价(万)": ["行限价(万)", "行限价（万）", "行限价"],
    "数量": ["数量", "采购数量"],
    "未含税单价(万)": ["未含税单价(万)", "未含税单价（万）", "未含税单价"],
    "税率（%）": ["税率（%）", "税率(%)", "税率（％）", "税率"],
    "含税单价(万)": ["含税单价(万)", "含税单价（万）", "含税单价"],
    "未含税合价(万)": ["未含税合价(万)", "未含税合价（万）", "未含税合价"],
    "含税合价(万)": ["含税合价(万)", "含税合价（万）", "含税合价"],
}

# 导出汇总表使用的列顺序（“万”统一写成“万元”）
# 「报价明细」严格按用户确认的列输出（含“技术规范书ID”）
SUMMARY_COLUMNS = [
    ("序号", 6),
    ("省份", 8),
    ("包号", 10),
    ("分包编号", 18),
    ("清单类别", 20),
    ("技术规范书ID", 24),
    ("物料名称（国网型号）", 60),
    ("电子红本型号（江南型号）", 26),
    ("单位", 7),
    ("数量", 10),
    ("红本价(万元)", 13),
    ("未含税单价(万元)", 15),
    ("税率%", 9),
    ("含税合价(万元)", 16),
    ("含税单价(万元)", 15),
    ("状态", 11),
]


def non_zero(value: Optional[float]) -> Optional[float]:
    """0 或空值统一按“未填”处理（导出时显示为空白）。"""
    if value is None:
        return None
    return None if abs(value) < 1e-9 else value


def round6(value: Optional[float]) -> Optional[float]:
    """按财务习惯四舍五入到 6 位小数（ROUND_HALF_UP，和 Excel 的 ROUND 一致）。"""
    if value is None:
        return None
    return float(Decimal(str(float(value))).quantize(Decimal("0.000001"),
                                                     rounding=ROUND_HALF_UP))


# --------------------------------------------------------------------------------------
# “货物清单”格式：物料长描述是 键:值 形式，需要转成国网型号的逗号形式
# 例：低压电力电缆-型号:YJV,导体材质:铜,截面mm2:25/16,芯数:4+1芯,阻燃特性:ZC,铠装形式:22,特殊要求:普通
#  → 低压电力电缆,YJV,铜,25/16,4+1芯,ZC,22,普通
# --------------------------------------------------------------------------------------

# 货物清单的列名（分标名称/包号/物料长描述/数量…）
GOODS_COLUMN_ALIASES: Dict[str, List[str]] = {
    "分标名称": ["分标名称", "标段名称", "标包名称"],
    "包号": ["包号", "分包号"],
    "包名称": ["包名称", "分包名称", "包描述"],
    "行号": ["网省采购申请号", "网省采购申请行号", "采购申请号", "行号"],
    "物料长描述": ["物料长描述", "物料描述", "物料名称", "规格型号"],
    "扩展描述": ["物料扩展描述", "扩展描述"],
    "单位": ["单位", "计量单位"],
    "数量": ["数量", "采购数量"],
}

# 物料长描述里的字段名 → 统一字段名
DESC_FIELD_ALIAS: Dict[str, str] = {
    "型号": "型号",
    "导体材质": "导体",
    "截面mm2": "截面",
    "标称截面mm2": "截面",
    "芯数": "芯数",
    "阻燃特性": "阻燃",
    "是否阻燃": "阻燃",
    "防护特性": "阻燃",
    "铠装形式": "铠装",
    "铠装及外护套形式": "铠装",
    "特殊要求": "特殊",
    "是否纵向阻水": "阻水",
    "电压等级": "电压",
}


def parse_material_desc(text: Any) -> Tuple[str, Dict[str, str]]:
    """拆解“类别-字段:值,字段:值…”形式的物料长描述，返回（类别, 字段字典）。"""
    s = str(text or "").strip()
    if not s:
        return "", {}
    idx = len(s)
    for sep in ("-", ":"):
        i = s.find(sep)
        if i != -1:
            idx = min(idx, i)
    category = s[:idx].strip()
    rest = s[idx + 1:] if idx < len(s) else ""
    fields: Dict[str, str] = {}
    for part in re.split(r"[,，]", rest):
        part = part.strip()
        if not part:
            continue
        for sep in (":", "："):
            if sep in part:
                k, v = part.split(sep, 1)
                key = DESC_FIELD_ALIAS.get(k.strip(), k.strip())
                fields[key] = v.strip()
                break
    if "芯数" in fields:
        # “4 1芯” → “4+1芯”
        fields["芯数"] = re.sub(r"\s+", "+", fields["芯数"].replace("+", " "))
    return category, fields


def canonical_from_desc(text: Any) -> str:
    """物料长描述 → 国网型号（逗号形式）；不是键值格式就原样返回。"""
    s = str(text or "").strip()
    if not s:
        return ""
    if ":" not in s and "：" not in s:
        return s                      # 已经是国网型号逗号写法
    category, f = parse_material_desc(s)
    if not category or not f:
        return s
    g = lambda k: f.get(k, "")
    if category == "低压电力电缆":
        parts = [category, g("型号"), g("导体"), g("截面"), g("芯数"),
                 g("阻燃"), g("铠装") or "无铠装", g("特殊") or "普通"]
    elif category == "电力电缆" or "电压" in f:
        parts = [category, g("电压"), g("型号"), g("截面"), g("芯数"),
                 g("铠装") or "无铠装", g("阻燃") or "无阻燃", g("阻水") or "无阻水"]
    elif category == "控制电缆":
        parts = [category, g("型号"), g("截面"), g("芯数"),
                 g("阻燃") or "不阻燃", g("铠装") or g("特殊") or "普通"]
    elif category.startswith("架空绝缘"):
        return f"{category}-电压等级:{g('电压')},型号:{g('型号')},标称截面mm2:{g('截面')}"
    else:
        parts = [category] + [v for v in f.values() if v]
    return ",".join(p for p in parts if p)


def _find_goods_header(ws) -> Optional[Tuple[int, Dict[str, int]]]:
    """判断是不是“货物清单”格式（有物料长描述列），返回（表头行, 列映射）。"""
    for r in range(1, min(30, ws.max_row or 1) + 1):
        cells: Dict[int, str] = {}
        for c in range(1, (ws.max_column or 0) + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                cells[c] = normalize_name(v)
        if not cells:
            continue
        texts = list(cells.values())
        has_qty = any(t == "数量" for t in texts)
        has_long = any("长描述" in t for t in texts)
        has_short = any(t.startswith("物料名称") for t in texts)
        has_desc = any("物料描述" in t for t in texts)
        has_pkg = any(t in ("包号", "分包名称", "包名称") for t in texts)
        if not has_qty:
            continue
        # 货物清单：有“物料长描述”，或有“物料描述”且没有“物料名称”、且有包号
        if not (has_long or (has_desc and not has_short and has_pkg)):
            continue
        mapping: Dict[str, int] = {}
        for std, aliases in GOODS_COLUMN_ALIASES.items():
            for alias in [std] + list(aliases):
                target = normalize_name(alias)
                found = None
                for idx, text in cells.items():
                    if text == target:
                        found = idx
                        break
                if found is not None:
                    mapping[std] = found
                    break
        # 长描述列优先（避免把“物料名称”认成短描述）
        for idx, text in cells.items():
            if "长描述" in text:
                mapping["物料长描述"] = idx
                break
        # 包名称列常没有表头（紧跟在“包号”右边），按位置补上
        if "包名称" not in mapping and "包号" in mapping:
            nxt = mapping["包号"] + 1
            if nxt not in mapping.values():
                mapping["包名称"] = nxt
        if "物料长描述" in mapping and "数量" in mapping:
            return r, mapping
    return None


def _province_from_workbook(wb) -> str:
    """从“采购批次名称”（表头 + 下方取值）里取省份，如 国网江苏电力… → 江苏。"""
    for ws in wb.worksheets:
        max_r = min(ws.max_row or 1, 60)
        max_c = min(ws.max_column or 1, 80)
        for r in range(1, max_r + 1):
            row = [ws.cell(row=r, column=c).value for c in range(1, max_c + 1)]
            for i, v in enumerate(row):
                if v is None or "采购批次名称" not in str(v):
                    continue
                # 先看同一行右边的值，再看同一列下方的几行
                candidates = [x for x in row[i + 1:] if x is not None]
                for dr in range(1, 6):
                    if r + dr <= max_r:
                        below = ws.cell(row=r + dr, column=i + 1).value
                        if below is not None:
                            candidates.append(below)
                for cand in candidates:
                    m = re.search(r"国网([\u4e00-\u9fa5]{2,4})电力", str(cand))
                    if m:
                        return m.group(1)
    return ""


# --------------------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------------------

def normalize_name(text: Any) -> str:
    """把物料名称/型号规整成便于比较的形式（仅做无损规整，不改变语义）。

    - 全角转半角（NFKC）
    - 去掉所有空白
    - 中文标点统一成英文标点
    - 英文字母统一大写
    """
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text))
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", "", s)
    s = (s.replace("，", ",").replace("；", ";").replace("：", ":")
          .replace("（", "(").replace("）", ")").replace("×", "*")
          .replace("／", "/").replace("、", ","))
    s = s.replace("—", "-").replace("－", "-").replace("～", "~")
    s = re.sub(r",+", ",", s)
    s = s.strip(",;: ")
    return s.upper()


def to_number(value: Any) -> Optional[float]:
    """把单元格内容转成数字；转不了返回 None。兼容文本数字、全角数字、千分位。"""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = unicodedata.normalize("NFKC", str(value)).strip()
    s = s.replace(",", "").replace("，", "").replace("\u3000", "").replace(" ", "")
    if not s:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return float(m.group())
    except ValueError:
        return None


def fmt_num(value: Optional[float], ndigits: int = 6) -> str:
    """数字转字符串（去掉多余的 0），用于写入文本格式的报价单元格。"""
    if value is None:
        return ""
    s = f"{value:.{ndigits}f}".rstrip("0").rstrip(".")
    return s if s not in ("", "-0") else "0"


def parse_source_name(filename: str) -> Tuple[str, str]:
    """从文件名解析（类别, 省份）。

    例：'1kV架空绝缘导线-河南_报价方式-单价_20261113154829.xlsx' → ('1kV架空绝缘导线', '河南')
    省份必须是真实省份名（北京/河南/内蒙古…），否则留空，后面再从“项目单位”补。
    """
    stem = os.path.splitext(os.path.basename(filename))[0]

    def known(pv: str) -> bool:
        return any(pv == p or pv.startswith(p) for p in PROVINCES)

    m = re.match(r"^(.*?)[-_]([\u4e00-\u9fa5]{2,6})_", stem)
    if m and known(m.group(2)):
        return m.group(1).strip("_- "), m.group(2)
    m = re.match(r"^(.*?)[-_]([\u4e00-\u9fa5]{2,6})$", stem)
    if m and known(m.group(2)):
        return m.group(1).strip("_- "), m.group(2)
    # 文件名里没写省份时，去掉“_报价方式-单价_时间”这类后缀作为类别
    cat = re.split(r"[_]|[（(]", stem, 1)[0].strip("_- ")
    return cat or stem, ""


VOLTAGE_PREFIXES = ("AC", "DC")
NOT_MODEL = {"KV", "MM", "MM2", "MW", "KVA", "KVAR", "M", "V"}
_MODEL_FALLBACK_RE = re.compile(r"[A-Z]{2,}[0-9]*")

# 江南型号里常见的阻燃/耐火/护套前缀，用来提取“型号主干字母”
HONGBEN_PREFIXES = {
    "Z", "ZC", "ZA", "ZB", "ZR", "ZCN", "ZAN", "ZBN",
    "NH", "N", "WDZ", "WDZA", "WDZB", "WDZC", "WDZN",
    "WDZAN", "WDZBN", "WDZCN", "KV", "MM", "MM2", "M",
}


def letter_runs(text: str) -> List[str]:
    """取出文本里连续的英文大写字母段，如 'ZC-YJV22-8.7KV' → ['ZC','YJV','KV']。"""
    return re.findall(r"[A-Z]+", (text or "").upper())


def model_consistent(guowang: str, hongben: str) -> bool:
    """国网型号与电子红本型号的“英文字母型号”是否一致。

    例：`电力电缆,AC10kV,YJV,240,3,22,ZC,无阻水`  vs  `ZC-YJV22-8.7KV 3*240` → 一致（YJV）
        `架空绝缘导线,AC10kV,JKTRYJ,35`            vs  `JKYJ-10KV 1*35`        → 不一致（JKTRYJ≠JKYJ）
    """
    if not guowang or not hongben:
        return False
    g = model_token(guowang)
    if not g:
        return False
    runs = [r for r in letter_runs(hongben) if r not in HONGBEN_PREFIXES]
    return any(r == g or g in r or r in g for r in runs)


def guowang_spec(name: str) -> Optional[Tuple[str, str]]:
    """从国网型号里取出（截面规格, 芯数规格），如 ('150/95', '4+1芯')、('240', '3')。"""
    t = [x.strip() for x in (name or "").replace("，", ",").split(",") if x.strip()]
    if not t:
        return None
    first, n = t[0], len(t)
    if first in ("低压电力电缆", "布电线", "电力电缆"):
        return (t[3] if n > 3 else ""), (t[4] if n > 4 else "")
    if first == "控制电缆":
        return (t[2] if n > 2 else ""), (t[3] if n > 3 else "")
    if first.startswith("架空绝缘"):
        return (t[3] if n > 3 else ""), ""
    if first == "计算机电缆":
        return (t[1] if n > 1 else ""), ""
    return None


def hongben_spec(hongben: str) -> Tuple[List[int], List[float]]:
    """从电子红本型号里取出（芯数列表, 截面列表）。

    例：`ZC-YJV22-8.7KV 3*240` → ([3], [240])
        `ZC-YJV 4*150+1*70`    → ([4, 1], [150, 70])
        `JKLGYJ-10KV 240/30`   → ([], [240, 30])
    """
    counts: List[int] = []
    sizes: List[float] = []
    for token in re.split(r"[\s\-]+", (hongben or "").upper()):
        if not token or "KV" in token:
            continue
        pairs = re.findall(r"(\d+)\*(\d+(?:\.\d+)?)", token)
        if pairs:
            counts.extend(int(a) for a, _ in pairs)
            sizes.extend(float(b) for _, b in pairs)
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)?", token):
            sizes.extend(float(x) for x in token.split("/"))
    return counts, sizes


def spec_numbers_changed(guowang: str, hongben: str) -> bool:
    """转换后“规格数字”是否发生变化（主截面、第二截面/零线、芯数）。

    例：国网 `150/95  4+1芯` → 江南 `4*150+1*70`（零线 95→70）→ 变化，需人工核对。
    """
    spec = guowang_spec(guowang)
    if not spec or not hongben:
        return False
    size_s, core_s = spec
    counts_h, sizes_h = hongben_spec(hongben)
    if not sizes_h:
        return False
    size_nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", size_s)]
    if not size_nums:
        return False
    if abs(size_nums[0] - sizes_h[0]) > 1e-6:
        return True
    if len(size_nums) > 1 and len(sizes_h) > 1 and abs(size_nums[1] - sizes_h[1]) > 1e-6:
        return True
    core_nums = [int(float(x)) for x in re.findall(r"\d+(?:\.\d+)?", core_s)]
    if core_nums and counts_h and core_nums != counts_h:
        return True
    return False


def model_token(text: str) -> str:
    """取出“型号代号”那一段，如 YJV / YJLV / JKLYJ / ERF / BV。

    注意：`电力电缆,AC10kV,YJV,...` 的第 2 段是电压而不是型号，
    `低压电力电缆,YJV,铜,...` 的第 2 段才是型号，所以按“像型号的字母段”来识别。
    """
    tokens = [t for t in normalize_name(text).split(",") if t]
    for t in tokens:
        if (re.fullmatch(r"[A-Z][A-Z0-9\-]{1,}", t)
                and re.search(r"[A-Z]{2}", t)
                and not t.startswith(VOLTAGE_PREFIXES)):
            return t
    for t in tokens:
        for m in _MODEL_FALLBACK_RE.finditer(t):
            s = m.group(0)
            if s.startswith(VOLTAGE_PREFIXES) or s in NOT_MODEL:
                continue
            return s
    return tokens[1] if len(tokens) > 1 else ""


# --------------------------------------------------------------------------------------
# 型号数据库
# --------------------------------------------------------------------------------------

class ModelDatabase:
    """《国网型号 转 江南型号.xlsx》→ 型号数据库 + 用户映射库。"""

    DB_SHEET_CANDIDATES = ["型号数据库", "型号库", "数据库"]
    PLACEHOLDER = {UNMATCHED_LABEL, "", "NONE", "无", "-"}

    def __init__(self) -> None:
        self.path: str = ""
        self.entries: List[Dict[str, str]] = []      # 原始顺序
        self._by_norm: Dict[str, Dict[str, str]] = {}  # 归一化国网型号 → 条目
        self._keys: List[str] = []                    # 归一化国网型号列表（模糊匹配用）
        self.user_map: Dict[str, Dict[str, str]] = {}      # 归一化物料名称 → {guowang, hongben}
        self.user_map_path: str = ""

    # ---------------- 载入 ----------------

    def load(self, path: str) -> int:
        """载入型号数据库，返回有效条目数。"""
        wb = load_workbook(path, data_only=True, read_only=True)
        try:
            ws = None
            for name in self.DB_SHEET_CANDIDATES:
                if name in wb.sheetnames:
                    ws = wb[name]
                    break
            if ws is None:
                # 兜底：取行数最多的表
                ws = max(wb.worksheets, key=lambda s: s.max_row or 0)

            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                raise ValueError("型号数据库工作表为空")

            # 定位表头行（含“国网型号”字样的行）
            header_idx = 0
            for i, row in enumerate(rows[:20]):
                cells = [normalize_name(c) for c in row if c is not None]
                if any("国网型号" in c for c in cells):
                    header_idx = i
                    break
            header = [normalize_name(c) for c in rows[header_idx]]
            col_name = col_gn = col_hb = None
            for i, h in enumerate(header):
                if h in ("名称", "类别", "分类", "物料类别"):
                    col_name = i
                elif h == "国网型号":
                    col_gn = i
                elif "电子红本型号" in h or "江南型号" in h or "红本型号" in h:
                    col_hb = i
            if col_gn is None:
                raise ValueError("型号数据库中找不到“国网型号”列")
            if col_hb is None:
                raise ValueError("型号数据库中找不到“电子红本型号”列")

            entries: List[Dict[str, str]] = []
            by_norm: Dict[str, Dict[str, str]] = {}
            for row in rows[header_idx + 1:]:
                if row is None:
                    continue
                gn = row[col_gn] if col_gn < len(row) else None
                if gn is None or str(gn).strip() == "":
                    continue
                hb = row[col_hb] if col_hb < len(row) else None
                category = row[col_name] if col_name is not None and col_name < len(row) else ""
                hb_s = "" if hb is None else str(hb).strip()
                if hb_s in self.PLACEHOLDER:
                    hb_s = ""
                item = {
                    "category": "" if category is None else str(category).strip(),
                    "guowang": str(gn).strip(),
                    "hongben": hb_s,
                    "norm": normalize_name(gn),
                }
                if not item["norm"]:
                    continue
                entries.append(item)
                by_norm.setdefault(item["norm"], item)

            self.path = path
            self.entries = entries
            self._by_norm = by_norm
            self._keys = list(by_norm.keys())
            return len(entries)
        finally:
            wb.close()

    def load_user_map(self, path: str) -> int:
        """载入（或初始化）用户映射库 JSON。"""
        self.user_map_path = path
        self.user_map = {}
        if path and os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as fh:
                    data = json.load(fh)
                items = data.get("items", data) if isinstance(data, dict) else {}
                for key, val in items.items():
                    if isinstance(val, dict) and val.get("guowang"):
                        self.user_map[normalize_name(key)] = {
                            "name": str(val.get("name") or key),
                            "guowang": str(val["guowang"]).strip(),
                            "hongben": str(val.get("hongben") or "").strip(),
                            "ts": str(val.get("ts") or ""),
                        }
            except Exception:
                self.user_map = {}
        return len(self.user_map)

    def save_user_map(self) -> None:
        if not self.user_map_path:
            return
        os.makedirs(os.path.dirname(os.path.abspath(self.user_map_path)), exist_ok=True)
        payload = {
            "version": 1,
            "updated": time.strftime("%Y-%m-%d %H:%M:%S"),
            "items": self.user_map,
        }
        tmp = self.user_map_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
        os.replace(tmp, self.user_map_path)

    # ---------------- 查询 ----------------

    @property
    def loaded(self) -> bool:
        return bool(self.entries)

    def hongben_for_guowang(self, guowang: str) -> str:
        item = self._by_norm.get(normalize_name(guowang))
        return item["hongben"] if item else ""

    def remember(self, material_name: str, guowang: str, hongben: str = "") -> None:
        """把人工确认的对应关系写入用户映射库（自动补全电子红本型号）。"""
        key = normalize_name(material_name)
        if not key:
            return
        hb = (hongben or "").strip() or self.hongben_for_guowang(guowang)
        self.user_map[key] = {
            "name": material_name.strip(),
            "guowang": guowang.strip(),
            "hongben": hb,
            "ts": time.strftime("%Y-%m-%d %H:%M:%S"),
        }

    def forget(self, material_name: str) -> bool:
        key = normalize_name(material_name)
        return self.user_map.pop(key, None) is not None

    def match(self, material_name: str) -> Dict[str, Any]:
        """匹配单条物料名称。

        返回 {'status', 'guowang', 'hongben', 'score', 'candidates'}；
        未匹配时 guowang/hongben 为空，candidates 为候选列表（仅供人工挑选）。
        """
        key = normalize_name(material_name)
        # 1) 用户映射库优先（人工确认过的结果不被覆盖）
        if key in self.user_map:
            hit = self.user_map[key]
            hb = hit.get("hongben") or self.hongben_for_guowang(hit["guowang"])
            return {"status": STATUS_USER, "guowang": hit["guowang"], "hongben": hb,
                    "score": 1.0, "candidates": []}
        # 2) 型号数据库逐字匹配
        item = self._by_norm.get(key)
        if item:
            return {"status": STATUS_EXACT, "guowang": item["guowang"],
                    "hongben": item["hongben"], "score": 1.0, "candidates": []}
        # 3) 未匹配 → 给候选
        return {"status": STATUS_NONE, "guowang": "", "hongben": "", "score": 0.0,
                "candidates": self.candidates(material_name)}

    # ---------------- 候选推荐 ----------------

    @staticmethod
    def _tokens(text: str) -> List[str]:
        return [t for t in normalize_name(text).split(",") if t]

    def _score(self, name: str, entry_norm: str) -> Tuple[float, int, int, int]:
        """相似度打分：整体相似度 + 分段重合 + 型号/规格/品类一致性。"""
        a, b = normalize_name(name), entry_norm
        if a == b:
            return 1.0, 1, 1, 1
        sm = difflib.SequenceMatcher(None, a, b).ratio()
        ta, tb = self._tokens(a), self._tokens(b)
        common = len(set(ta) & set(tb))
        token = common / max(len(ta), len(tb), 1)
        # 数字（截面/芯数）是否一致
        na = sorted(re.findall(r"\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)?(?:\+\d+)?", a))
        nb = sorted(re.findall(r"\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)?(?:\+\d+)?", b))
        num_same = 1 if na == nb else 0
        # 型号代号（YJV / JKLYJ / ERF…）是否一致
        ma, mb = model_token(a), model_token(b)
        model_same = 1 if (ma and ma == mb) else 0
        # 品类（第一段，如 电力电缆 / 低压电力电缆 / 架空绝缘导线）是否一致
        family_same = 1 if (ta and tb and ta[0] == tb[0]) else 0
        score = round(0.38 * sm + 0.30 * token + 0.12 * num_same
                      + 0.12 * model_same + 0.08 * family_same, 4)
        return score, model_same, num_same, family_same

    def candidates(self, material_name: str, limit: int = 8) -> List[Dict[str, Any]]:
        """返回最可能的若干个“国网型号”候选（含电子红本型号与相似度）。"""
        if not self._keys:
            return []
        scored: List[Tuple[float, int, int, int, str]] = []
        for norm in self._keys:
            score, model_same, num_same, family_same = self._score(material_name, norm)
            if score >= 0.45:
                scored.append((score, model_same, num_same, family_same, norm))
        # 排序优先级：同品类 > 同型号代号 > 规格数字一致 > 相似度
        # （型号代号/品类错等于换了产品，比铠装、阻燃代号差异严重得多）
        scored.sort(key=lambda x: (-x[3], -x[1], -x[2], -x[0]))
        out: List[Dict[str, Any]] = []
        seen: set = set()
        for score, _m, _n, _f, norm in scored:
            item = self._by_norm[norm]
            if item["guowang"] in seen:
                continue
            seen.add(item["guowang"])
            out.append({
                "guowang": item["guowang"],
                "hongben": item["hongben"],
                "category": item["category"],
                "score": score,
            })
            if len(out) >= limit:
                break
        return out


# --------------------------------------------------------------------------------------
# 报价清单读取
# --------------------------------------------------------------------------------------

@dataclass
class QuoteRow:
    """报价清单中的一行。"""

    uid: int
    source_path: str
    source_name: str          # 文件名（不含扩展名）
    category: str             # 由文件名解析的类别，如 1kV架空绝缘导线
    province: str             # 由文件名解析的省份，如 河南
    sheet: str
    excel_row: int
    values: Dict[str, str] = field(default_factory=dict)   # 列名 → 原始值（字符串）
    col_index: Dict[str, int] = field(default_factory=dict)  # 列名 → 列号（1 起）
    header_row: int = 1
    file_label: str = ""       # 导出文件名用的清单名（货物清单等，留空则用 category）
    # 匹配结果
    guowang: str = ""
    hongben: str = ""
    status: str = STATUS_NONE
    # 报价
    base_price: Optional[float] = None   # 红本导入的原始单价(万元，含税)
    cost_price: Optional[float] = None   # 调整后的出厂价(万元，含税)
    price_inc: Optional[float] = None    # 含税单价(万元)
    price: Optional[float] = None        # 未含税单价(万元) = 含税单价 / 1.13，导出用
    tax_rate: Optional[float] = None     # 税率(%)

    # ---- 便捷属性 ----
    @property
    def material_name(self) -> str:
        return self.values.get("物料名称", "")

    @property
    def package_name(self) -> str:
        return self.values.get("分包名称", "")

    @property
    def package_code(self) -> str:
        return self.values.get("分包编号", "")

    @property
    def quantity(self) -> Optional[float]:
        return to_number(self.values.get("数量"))

    @property
    def unit(self) -> str:
        return self.values.get("单位", "")

    @property
    def matched(self) -> bool:
        return bool(self.guowang)

    @property
    def letters_mismatch(self) -> bool:
        """国网型号与电子红本型号的英文字母型号是否不一致（需要人工核对，表格里标红）。"""
        return bool(self.guowang) and not model_consistent(self.guowang, self.hongben)

    @property
    def spec_mismatch(self) -> bool:
        """转换后规格数字（截面/芯数/零线）是否发生变化（需要人工核对，表格里标红）。"""
        return bool(self.guowang) and spec_numbers_changed(self.guowang, self.hongben)

    @property
    def tax(self) -> float:
        if self.tax_rate is not None:
            return self.tax_rate
        val = to_number(self.values.get("税率（%）"))
        return val if val is not None else 0.0

    @property
    def price_ex_tax(self) -> Optional[float]:
        """未含税单价(万元)。"""
        if self.price is not None:
            return self.price
        return to_number(self.values.get("未含税单价(万)"))

    @property
    def price_inc_tax(self) -> Optional[float]:
        """含税单价(万元)。"""
        if self.price_inc is not None:
            return self.price_inc
        p = self.price_ex_tax
        if p is None:
            return to_number(self.values.get("含税单价(万)"))
        if self.price is not None or self.tax_rate is not None:
            return mul6(p, 1 + self.tax / 100.0)
        return to_number(self.values.get("含税单价(万)"))

    @property
    def amount_ex_tax(self) -> Optional[float]:
        p, q = self.price_ex_tax, self.quantity
        return None if (p is None or q is None) else mul6(p, q)

    @property
    def amount_inc_tax(self) -> Optional[float]:
        """含税合价 = ROUND(未含税单价 × (1+税率) × 数量, 6)。"""
        if self.price_ex_tax is None or self.quantity is None:
            return None
        return amount_from_untaxed(self.price_ex_tax, self.tax, self.quantity)


class QuoteReadError(Exception):
    pass


# 清单里“合计/备注/说明”之类非数据行，物料名称列也会被填上文字，需要剔除
NOISE_NAME_PATTERN = re.compile(
    r"^(合计|小计|总计|总价|总金额|备注|说明|注[:：]|以下空白|本清单)"
    r"|以技术规范书为准|清单数量|本页小计|大写金额"
)


PROVINCES = ["北京", "天津", "河北", "山西", "山东", "河南", "上海", "江苏", "浙江",
             "安徽", "福建", "湖北", "湖南", "江西", "四川", "重庆", "陕西", "甘肃",
             "青海", "宁夏", "新疆", "西藏", "云南", "贵州", "广西", "广东", "海南",
             "内蒙古", "辽宁", "吉林", "黑龙江"]


def province_from_text(text: Any) -> str:
    """从“国网河南省电力公司”这类文字里取省份：河南。"""
    t = str(text or "")
    if not t:
        return ""
    m = re.search(r"国网([\u4e00-\u9fa5]{2,4}?)(?:省|市|自治区|电力)", t)
    if m and m.group(1):
        cand = m.group(1)
        for pv in PROVINCES:
            if cand.startswith(pv) or pv.startswith(cand):
                return pv
        return cand
    for pv in sorted(PROVINCES, key=len, reverse=True):
        if pv in t:
            return pv
    return ""


def is_noise_row(material_name: str) -> bool:
    """判断某一行是否为“合计/备注/说明”等非数据行。"""
    name = normalize_name(material_name)
    if not name:
        return True
    return bool(NOISE_NAME_PATTERN.search(name))


def _find_header(ws) -> Tuple[int, Dict[str, int]]:
    """在前 40 行里找到表头行，并返回 {标准列名: 列号}。"""
    max_scan = min(40, ws.max_row or 1)
    for r in range(1, max_scan + 1):
        cells = {}
        for c in range(1, (ws.max_column or 0) + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            cells[c] = normalize_name(v)
        if not cells:
            continue
        mapping: Dict[str, int] = {}
        for std, aliases in HEADER_ALIASES.items():
            # 先找标准列名本身，再依次尝试别名，避免“物料描述/物料名称”并存时认错列
            for alias in [std] + list(aliases):
                target = normalize_name(alias)
                matched = None
                for idx, text in cells.items():
                    if text == target:
                        matched = idx
                        break
                if matched is not None:
                    mapping[std] = matched
                    break
        # 兜底：表头带单位时（如“数量（米）”“未含税单价（万元）”）按前缀识别
        used_cols = set(mapping.values())
        for std in HEADER_ALIASES:
            if std in mapping:
                continue
            prefix = normalize_name(std)
            for idx, text in cells.items():
                if idx in used_cols:
                    continue
                if text.startswith(prefix):
                    mapping[std] = idx
                    used_cols.add(idx)
                    break
        if "物料名称" in mapping and len(mapping) >= 2:
            return r, mapping
    raise QuoteReadError("未找到表头（需要包含“物料名称”“数量”等列）")


def read_quote_workbook(path: str) -> List[QuoteRow]:
    """读取一个报价清单文件（通常只有一个“报价方式-单价”工作表）。"""
    if os.path.basename(path).startswith("~$"):
        return []
    if path.lower().endswith((".xls", ".xlsb")):
        raise QuoteReadError(f"{os.path.basename(path)} 是旧版/二进制格式，请另存为 .xlsx 后再导入")

    try:
        wb = load_workbook(path, data_only=True)
    except PermissionError:
        raise QuoteReadError(f"{os.path.basename(path)} 正被其他程序占用，请关闭后重试")
    except Exception as exc:
        raise QuoteReadError(f"{os.path.basename(path)} 打开失败：{exc}")

    rows: List[QuoteRow] = []
    try:
        stem = os.path.splitext(os.path.basename(path))[0]
        category, province = parse_source_name(path)
        goods_province = ""      # 货物清单：省份从“采购批次名称”里取
        # 同一工作簿常有重复工作表（如“货物明细表”和“货物明细表 (3)”），用行签名跨表去重
        seen_other_sheets: set = set()

        def _row_sig(vals: Dict[str, str]) -> tuple:
            # 不含“分包编号”：同一份清单的两张副本里包名称写法可能不同
            return (vals.get("分包名称", ""), vals.get("物料名称", ""),
                    vals.get("数量", ""), vals.get("网省采购申请行号", ""))

        for ws in wb.worksheets:
            # 跳过明显的非报价表
            if ws.max_row is None or ws.max_row < 2:
                continue

            # ---- 货物清单格式（物料长描述是 键:值 形式）----
            goods = _find_goods_header(ws)
            if goods:
                if not goods_province:
                    goods_province = _province_from_workbook(wb)
                g_header, g_col = goods
                last_name = ""
                this_sheet_sigs: set = set()
                for r in range(g_header + 1, ws.max_row + 1):
                    def gcell(key: str) -> str:
                        idx = g_col.get(key)
                        if idx is None:
                            return ""
                        v = ws.cell(row=r, column=idx).value
                        return "" if v is None else str(v).strip()
                    desc = gcell("物料长描述")
                    if not desc or is_noise_row(desc):
                        continue
                    canonical = canonical_from_desc(desc)
                    if not canonical:
                        continue
                    values: Dict[str, str] = {
                        "分包名称": gcell("包号"),
                        "分包编号": gcell("包名称"),
                        "物料名称": canonical,
                        "网省采购申请行号": gcell("行号"),
                        "扩展描述": gcell("扩展描述"),
                        "单位": gcell("单位"),
                        "数量": gcell("数量"),
                    }
                    sub_name = gcell("分标名称")
                    if sub_name:
                        last_name = sub_name
                    sig = _row_sig(values)
                    if sig in seen_other_sheets:
                        continue          # 与前面工作表里的行重复
                    this_sheet_sigs.add(sig)
                    rows.append(QuoteRow(
                        uid=0,
                        source_path=os.path.abspath(path),
                        source_name=stem,
                        category=sub_name or last_name or "货物清单",
                        province=goods_province or province,
                        sheet=ws.title,
                        excel_row=r,
                        values=values,
                        col_index=dict(g_col),
                        header_row=g_header,
                        file_label=stem or "货物清单",
                    ))
                seen_other_sheets |= this_sheet_sigs
                continue

            try:
                header_row, colmap = _find_header(ws)
            except QuoteReadError:
                continue
            for r in range(header_row + 1, ws.max_row + 1):
                name = ""
                if "物料名称" in colmap:
                    raw = ws.cell(row=r, column=colmap["物料名称"]).value
                    name = "" if raw is None else str(raw).strip()
                if is_noise_row(name):
                    continue
                values: Dict[str, str] = {}
                for std, cidx in colmap.items():
                    v = ws.cell(row=r, column=cidx).value
                    values[std] = "" if v is None else str(v).strip()
                if not province:
                    for k in ("项目单位", "需求单位", "项目单位名称", "工程名称", "工程项目名称"):
                        got_prov = province_from_text(values.get(k, ""))
                        if got_prov:
                            province = got_prov
                            break
                rows.append(QuoteRow(
                    uid=0,
                    source_path=os.path.abspath(path),
                    source_name=stem,
                    category=category,
                    province=province,
                    sheet=ws.title,
                    excel_row=r,
                    values=values,
                    col_index=dict(colmap),
                    header_row=header_row,
                ))
    finally:
        wb.close()
    return rows


# 本程序导出的文件，再次导入文件夹时应当跳过，避免重复计数
EXPORT_ARTIFACT_MARKERS = ("_已报价", "报价汇总_", "型号补录清单")


def is_export_artifact(filename: str) -> bool:
    base = os.path.basename(filename)
    return any(marker in base for marker in EXPORT_ARTIFACT_MARKERS)


def iter_quote_files(folder: str, max_depth: int = 3) -> List[str]:
    """列出文件夹下的清单文件，**包含子文件夹**（如把“架空绝缘导线”放在子目录里）。"""
    found: List[str] = []
    base_depth = folder.rstrip("\\/").count(os.sep)
    for root, dirs, files in os.walk(folder):
        depth = root.rstrip("\\/").count(os.sep) - base_depth
        dirs[:] = [d for d in dirs if not d.startswith(".") and d != "__pycache__"
                   and depth < max_depth]
        for name in sorted(files):
            if not name.lower().endswith((".xlsx", ".xlsm", ".xls")):
                continue
            if name.startswith("~$") or "转" in name or is_export_artifact(name):
                continue
            found.append(os.path.join(root, name))
    return found


def read_quote_folder(folder: str) -> Tuple[List[QuoteRow], List[str]]:
    """读取文件夹（含子文件夹）下所有报价清单（跳过临时文件、本程序的导出件与映射表）。"""
    rows: List[QuoteRow] = []
    errors: List[str] = []
    for path in iter_quote_files(folder):
        name = os.path.basename(path)
        try:
            got = read_quote_workbook(path)
        except QuoteReadError as exc:
            errors.append(str(exc))
            continue
        except Exception as exc:      # 单个脏文件不影响整批
            errors.append(f"{name}：读取失败（{exc}）")
            continue
        if not got:
            errors.append(f"{name}：未识别到报价行，已跳过（请确认是国网 2.0 报价清单）")
            continue
        rows.extend(got)
    return rows, errors


# --------------------------------------------------------------------------------------
# 名称索引与匹配应用
# --------------------------------------------------------------------------------------

@dataclass
class NameInfo:
    name: str
    guowang: str = ""
    hongben: str = ""
    status: str = STATUS_NONE
    candidates: List[Dict[str, Any]] = field(default_factory=list)
    count: int = 0
    quantity: float = 0.0
    sources: str = ""

    @property
    def matched(self) -> bool:
        return bool(self.guowang)

    @property
    def mismatch(self) -> bool:
        """型号字母不一致（国网型号 vs 电子红本型号），需人工核对。"""
        return bool(self.guowang) and not model_consistent(self.guowang, self.hongben)

    @property
    def spec_mismatch(self) -> bool:
        """转换后规格数字发生变化，需人工核对。"""
        return bool(self.guowang) and spec_numbers_changed(self.guowang, self.hongben)

    @property
    def needs_check(self) -> bool:
        """需要人工核对（字母不一致或规格数字变化）。"""
        return self.mismatch or self.spec_mismatch


def build_name_index(rows: Iterable[QuoteRow], db: ModelDatabase) -> Dict[str, NameInfo]:
    """按“物料名称”聚合，并完成匹配。"""
    index: Dict[str, NameInfo] = {}
    for row in rows:
        name = row.material_name
        info = index.get(name)
        if info is None:
            result = db.match(name)
            info = NameInfo(
                name=name,
                guowang=result["guowang"],
                hongben=result["hongben"],
                status=result["status"],
                candidates=result.get("candidates", []),
            )
            index[name] = info
        info.count += 1
        qty = row.quantity
        if qty is not None:
            info.quantity += qty
        if info.sources:
            if row.province and row.province not in info.sources:
                info.sources += "、" + row.province
        else:
            info.sources = row.province
    return index


def apply_index(rows: Iterable[QuoteRow], index: Dict[str, NameInfo]) -> None:
    """把名称级匹配结果写回每一行。"""
    for row in rows:
        info = index.get(row.material_name)
        if info is None:
            row.guowang, row.hongben, row.status = "", "", STATUS_NONE
        else:
            row.guowang = info.guowang
            row.hongben = info.hongben
            row.status = info.status


def confirm_name(index: Dict[str, NameInfo], name: str, guowang: str,
                 hongben: str = "", status: str = STATUS_MANUAL) -> NameInfo:
    """人工确认一条物料名称的型号（同时更新索引）。"""
    info = index.get(name)
    if info is None:
        info = NameInfo(name=name)
        index[name] = info
    info.guowang = guowang.strip()
    info.hongben = (hongben or "").strip()
    info.status = status if info.guowang else STATUS_NONE
    return info


# --------------------------------------------------------------------------------------
# 导出：报价汇总工作簿
# --------------------------------------------------------------------------------------

THIN = Side(style="thin", color="FFBFBFBF")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_HEAD_BOTTOM = Border(left=THIN, right=THIN, top=THIN,
                            bottom=Side(style="medium", color="FF7F7F7F"))

# 导出表格：表头加粗+粗下边框；正文白底，相邻包用淡橙底纹交替区分（不改变数字）
FONT_HEAD = Font(name="微软雅黑", size=10, bold=True, color="FF000000")
FONT_BODY = Font(name="微软雅黑", size=10)
FONT_BODY_RED = Font(name="微软雅黑", size=10, color="FFC00000")
FONT_BODY_RED_BOLD = Font(name="微软雅黑", size=10, bold=True, color="FFC00000")
FONT_BOLD = Font(name="微软雅黑", size=10, bold=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=False)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def clean_number(value: Any) -> Any:
    """把 732.0 这类“整数值的浮点数”转成整数 732，避免显示成 732.0 / 732.。"""
    if isinstance(value, bool) or value is None:
        return value
    try:
        if isinstance(value, float):
            if value != value or value in (float("inf"), float("-inf")):
                return value
            if float(value).is_integer():
                return int(value)
            return value
        if isinstance(value, Decimal):
            if value == value.to_integral_value():
                return int(value)
            return float(value)
    except Exception:
        return value
    return value


def _text_width_units(text: Any) -> int:
    """按 Excel 列宽单位估算文本宽度（中日韩字符按 2 计）。"""
    total = 0
    for ch in str(text):
        total += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return total


def _style_array(wb, font=None, fill=None, border=None, numfmt=None, align=None):
    """返回可直接赋给 cell._style 的样式数组（按工作簿缓存，绕开 openpyxl 的哈希去重）。"""
    cache = wb.__dict__.setdefault("_fast_style_cache", {})
    key = (id(font), id(fill), id(border), numfmt, id(align))
    arr = cache.get(key)
    if arr is None:
        from openpyxl.styles.cell_style import StyleArray
        arr = StyleArray([
            wb._fonts.add(font) if font is not None else 0,
            wb._fills.add(fill) if fill is not None else 0,
            wb._borders.add(border) if border is not None else 0,
            wb._number_formats.add(numfmt) if numfmt else 0,
            0,                                  # protection
            wb._alignments.add(align) if align is not None else 0,
            0, 0, 0,                            # pivot / quotePrefix / …
        ])
        cache[key] = arr
    return arr


_FILL_CACHE: Dict[str, Any] = {}


def _solid_fill(color: str):
    """同色底纹复用同一个 PatternFill 对象（原来每格都新建）。"""
    f = _FILL_CACHE.get(color)
    if f is None:
        f = PatternFill("solid", fgColor=color)
        _FILL_CACHE[color] = f
    return f


def _write_table(ws, start_row: int, headers: List[Tuple[str, int]],
                 data: List[List[Any]], *, wrap_cols: Iterable[int] = (),
                 unmatched_flags: Optional[List[bool]] = None,
                 red_flags: Optional[List[bool]] = None,
                 number_formats: Optional[Dict[int, str]] = None,
                 row_fills: Optional[List[Optional[str]]] = None) -> int:
    """写一张带样式的表，返回下一行行号。自动估算换行行高。

    未匹配行用红色加粗字、型号字母不一致行用红色字；
    row_fills 可按行给浅色底纹（用于“相邻包交替底色”）。
    """
    wrap_cols = set(wrap_cols)
    number_formats = number_formats or {}
    widths: Dict[int, int] = {}
    wb = ws.parent
    white = _solid_fill("FFFFFF")
    head_style = _style_array(wb, FONT_HEAD, white, BORDER_HEAD_BOTTOM, None, ALIGN_CENTER)
    for c, (title, width) in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=title)
        cell._style = head_style
        ws.column_dimensions[get_column_letter(c)].width = width
        widths[c] = width
    ws.row_dimensions[start_row].height = 22
    r = start_row + 1
    ncol = len(headers)
    normal_plain = _style_array(wb, FONT_BODY, None, BORDER_ALL, None, ALIGN_LEFT)
    normal_wrap = _style_array(wb, FONT_BODY, None, BORDER_ALL, None, ALIGN_WRAP)
    red_plain = _style_array(wb, FONT_BODY_RED, None, BORDER_ALL, None, ALIGN_LEFT)
    red_wrap = _style_array(wb, FONT_BODY_RED, None, BORDER_ALL, None, ALIGN_WRAP)
    bold_plain = _style_array(wb, FONT_BODY_RED_BOLD, None, BORDER_ALL, None, ALIGN_LEFT)
    bold_wrap = _style_array(wb, FONT_BODY_RED_BOLD, None, BORDER_ALL, None, ALIGN_WRAP)
    numfmt_plain = {c: _style_array(wb, FONT_BODY, None, BORDER_ALL, fmt, ALIGN_LEFT)
                    for c, fmt in number_formats.items() if c not in wrap_cols}
    numfmt_wrap = {c: _style_array(wb, FONT_BODY, None, BORDER_ALL, fmt, ALIGN_WRAP)
                   for c, fmt in number_formats.items() if c in wrap_cols}
    band_cache: Dict[str, tuple] = {}

    for i, record in enumerate(data):
        flag = bool(unmatched_flags[i]) if unmatched_flags else False
        red = bool(red_flags[i]) if red_flags else False
        band = None
        if row_fills is not None and i < len(row_fills):
            band = row_fills[i]
        if band:
            styles = band_cache.get(band)
            if styles is None:
                fill = _solid_fill(band)
                base = bold_plain if flag else (red_plain if red else normal_plain)
                basew = bold_wrap if flag else (red_wrap if red else normal_wrap)
                styles = (
                    _style_array(wb, FONT_BODY_RED_BOLD if flag else (FONT_BODY_RED if red else FONT_BODY),
                                 fill, BORDER_ALL, None, ALIGN_LEFT),
                    _style_array(wb, FONT_BODY_RED_BOLD if flag else (FONT_BODY_RED if red else FONT_BODY),
                                 fill, BORDER_ALL, None, ALIGN_WRAP),
                    {c: _style_array(wb, FONT_BODY_RED_BOLD if flag else (FONT_BODY_RED if red else FONT_BODY),
                                     fill, BORDER_ALL, fmt, ALIGN_LEFT)
                     for c, fmt in number_formats.items() if c not in wrap_cols},
                )
                band_cache[band] = styles
        lines = 1
        for c, value in enumerate(record, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            wrap = c in wrap_cols
            if band:
                if wrap:
                    st = band_cache[band][1]
                elif c in numfmt_plain:
                    st = band_cache[band][2].get(c, band_cache[band][0])
                else:
                    st = band_cache[band][0]
            else:
                if wrap:
                    st = (bold_wrap if flag else (red_wrap if red else normal_wrap))
                elif c in numfmt_plain:
                    st = numfmt_plain[c]
                elif c in numfmt_wrap:
                    st = numfmt_wrap[c]
                else:
                    st = (bold_plain if flag else (red_plain if red else normal_plain))
            cell._style = st
            if c in number_formats:
                cell.number_format = number_formats[c]
            if wrap and value not in (None, ""):
                usable = max(widths.get(c, 12) - 2, 4)
                lines = max(lines, -(-_text_width_units(value) // usable))
        if lines > 1:
            ws.row_dimensions[r].height = min(16 * lines + 6, 240)
        r += 1
    return r


DEFAULT_TAX = 13.0          # 默认税率（%）
BAND_COLOR = "FDEADA"          # 相邻包交替用的淡橙色底纹


def package_bands(rows: List["QuoteRow"]) -> List[Optional[str]]:
    """相邻包交替浅色底纹：第 1 个包白、第 2 个包淡橙、第 3 个白……"""
    order: Dict[Tuple[str, str], int] = {}
    bands: List[Optional[str]] = []
    for r in rows:
        key = (r.package_name, r.package_code)
        idx = order.setdefault(key, len(order))
        bands.append(BAND_COLOR if idx % 2 == 1 else None)
    return bands


_AL_MODEL = re.compile(r"^(YJLV|YJLV22|VLV|VLV22|JKL|BLV|LGJ|JKLV|JKLYJ|JKLGYJ)", re.I)


def _model_part(text: Any) -> str:
    """从国网型号/江南型号里取出“型号”那一段（兼容 型号:XXX 的写法）。"""
    t = str(text or "")
    m = re.search(r"型号[:：]\s*([A-Za-z0-9\-/.*]+)", t)
    if m:
        return m.group(1).upper()
    parts = [x.strip() for x in re.split(r"[,，]", t) if x.strip()]
    if len(parts) >= 2:
        return parts[1].upper()
    return t.upper()


def conductor_of(*texts: Any) -> str:
    """判断导体：返回 “铝” / “铜”。

    ① 字符串里出现“铝/铜”字样，直接用；
    ② 否则逐个字段找铝芯型号（YJLV / VLV / JKLYJ / JKLGYJ / BLV / LGJ…）；
    ③ 都判不出来时按铜处理。
    """
    for t in texts:
        s = str(t or "")
        if "铝" in s:
            return "铝"
        if "铜" in s:
            return "铜"
    for t in texts:
        text = str(t or "")
        for tok in re.split(r"[,，;；\s]+", text):
            tok = tok.strip()
            if not tok:
                continue
            if ":" in tok or "：" in tok:
                tok = re.split(r"[:：]", tok, 1)[1]
            if _AL_MODEL.match(tok.upper()):
                return "铝"
    return "铜"


def row_conductor(row: "QuoteRow") -> str:
    """这一行是铜电缆还是铝电缆（默认按铜处理）。"""
    return conductor_of(row.guowang, row.hongben, row.material_name) or "铜"


def _fnum(v: float) -> str:
    """把数字写成 Excel 公式里用的字符串（去掉多余的 .0）。"""
    s = f"{Decimal(str(float(v))).normalize():f}"
    return "0" if s in ("", "-0") else s


def _price_formulas(r: int, cost_pct: float, cost_delta: float,
                    quote_pct: float, quote_delta: float) -> Tuple[str, str, str]:
    """返回（未含税单价, 含税合价, 含税单价）三列的 Excel 公式。

    未含税单价 = ROUND(红本价 × 出厂比例 × 报价比例 ÷ (1+税率), 6)   ← 中间不取整
    含税单价   = ROUND(未含税单价 × (1+税率), 6)
    含税合价   = ROUND(未含税单价 × (1+税率) × 数量, 6)

    列号：K=红本价、J=数量、L=未含税单价、M=税率、N=含税合价、O=含税单价。
    """
    num = f"K{r}*{_fnum(1 + cost_pct / 100.0)}"
    if cost_delta:
        num = f"({num}{'+' if cost_delta > 0 else '-'}{_fnum(abs(cost_delta))})"
    num = f"{num}*{_fnum(1 + quote_pct / 100.0)}"
    if quote_delta:
        num = f"({num}{'+' if quote_delta > 0 else '-'}{_fnum(abs(quote_delta))})"
    untaxed = f"=ROUND({num}/(1+M{r}/100),6)"
    inc = f"=ROUND(L{r}*(1+M{r}/100),6)"
    amount = f"=ROUND(L{r}*(1+M{r}/100)*J{r},6)"
    return untaxed, amount, inc


def export_summary(rows: List[QuoteRow], index: Dict[str, NameInfo], out_path: str,
                   *, db_path: str = "", with_prices: bool = False,
                   scope: str = "", cost_pct: float = 0.0, cost_delta: float = 0.0,
                   quote_pct: float = 0.0, quote_delta: float = 0.0,
                   quote_pct_al: Optional[float] = None,
                   quote_delta_al: Optional[float] = None,
                   formulas: bool = True) -> str:
    """导出“报价汇总工作簿”：报价明细 / 按包汇总 / 型号汇总 / 未匹配清单。

    with_prices=False（默认）：未含税单价、税率、含税单价、合价全部留空，由用户手动填写计算；
    with_prices=True：带上工具里已填写的价格，并把“含税单价/含税合价/未含税单价”写成 Excel 公式，
    按包汇总的“含税合计”用 SUMIFS 引用报价明细，改单价后会自动联动。
    型号字母不一致的行（如 JKTRYJ→JKYJ）整行文字标红，提示人工核对。
    """
    wb = Workbook()
    try:
        wb.calculation.fullCalcOnLoad = True      # 打开就重算，公式立刻显示数值
    except Exception:
        pass

    # ---------------- 报价明细（14 列，与界面一致） ----------------
    ws = wb.active
    ws.title = "报价明细"
    headers = SUMMARY_COLUMNS
    data: List[List[Any]] = []
    flags: List[bool] = []
    reds: List[bool] = []
    for i, row in enumerate(rows, start=1):
        excel_r = i + 1          # 表头在第 1 行，第 i 个数据行在 excel_r 行
        has_price = with_prices and (row.base_price is not None
                                     or row.price is not None
                                     or row.price_inc is not None)
        if has_price and formulas and row.base_price is not None:
            # 有红本价：含税单价按“红本价→出厂价→报价”公式联动（铜/铝各用各的报价参数）
            qp, qd = _quote_params_for(row, quote_pct, quote_delta, quote_pct_al, quote_delta_al)
            untaxed_f, amount_f, quote_f = _price_formulas(
                excel_r, cost_pct, cost_delta, qp, qd)
        elif has_price and formulas:
            # 只有手工填的单价：含税单价写数值，其余两列仍用公式引用
            untaxed_f = non_zero(row.price_ex_tax)
            amount_f = f"=ROUND(L{excel_r}*(1+M{excel_r}/100)*J{excel_r},6)"
            quote_f = f"=ROUND(L{excel_r}*(1+M{excel_r}/100),6)"
        elif has_price:
            untaxed_f = non_zero(row.price_ex_tax)
            amount_f = non_zero(row.amount_inc_tax)
            quote_f = non_zero(row.price_inc_tax)
        else:
            untaxed_f = amount_f = quote_f = None
        data.append([
            i,
            row.province,
            row.package_name,
            row.package_code,
            row.category or row.source_name,
            row.values.get("技术规范书ID", ""),
            row.material_name,
            row.hongben,
            row.unit,
            clean_number(row.quantity),
            clean_number(non_zero(row.base_price)) if with_prices else None,
            untaxed_f if has_price else None,
            clean_number((lambda t: t if t else DEFAULT_TAX)(
                non_zero(row.tax))) if (with_prices and has_price) else None,
            amount_f if has_price else None,
            quote_f if has_price else None,
            row.status,
        ])
        flags.append(not row.matched)
        reds.append(row.letters_mismatch or row.spec_mismatch)
    next_row = _write_table(
        ws, 1, headers, data,
        wrap_cols={7, 8},
        unmatched_flags=flags,
        red_flags=reds,
        row_fills=package_bands(rows),
        # 数量用“常规”格式，避免千分位/小数点造成的显示困扰（1396 而不是 1,396.）
        number_formats={10: "General", 11: "General", 12: "0.000000", 13: "General",
                        14: "0.000000", 15: "0.000000"},
    )
    if data:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{next_row - 1}"
    ws.freeze_panes = "A2"

    # ---------------- 按包汇总 ----------------
    # 含税合计 = 该包每一行「含税合价(万元)」的算术和（逐行都是 6 位小数的四舍五入值，
    # 用 Decimal 累加避免浮点误差），不再由单价重算。
    ws2 = wb.create_sheet("按包汇总")
    groups: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
    for row in rows:
        key = (row.category, row.province, row.package_name, row.package_code)
        g = groups.setdefault(key, {"rows": 0, "qty": 0.0, "amt_in": Decimal("0"),
                                    "priced": 0, "unmatched": 0, "mismatch": 0,
                                    "spec": 0, "names": set()})
        g["rows"] += 1
        g["qty"] += row.quantity or 0.0
        g["names"].add(row.material_name)
        amt_in = row.amount_inc_tax
        if amt_in is not None:
            g["amt_in"] += Decimal(str(amt_in))     # 直接累加明细里的“含税合价”
            g["priced"] += 1
        if not row.matched:
            g["unmatched"] += 1
        elif row.letters_mismatch:
            g["mismatch"] += 1
        elif row.spec_mismatch:
            g["spec"] += 1
    data2 = []
    for (cat, prov, pkg, code), g in groups.items():
        total = float(g["amt_in"].quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))
        if with_prices and g["priced"] and formulas:
            # 公式联动：直接汇总“报价明细”里该包的含税合价，改单价后自动更新
            def q(v: str) -> str:
                return '"' + str(v).replace('"', '""') + '"'
            cell = (f"SUMIFS(报价明细!$N:$N,报价明细!$C:$C,{q(pkg)},"
                    f"报价明细!$D:$D,{q(code)},报价明细!$B:$B,{q(prov)},"
                    f"报价明细!$E:$E,{q(cat)})")
            cell = "=" + cell
        elif with_prices and g["priced"]:
            cell = non_zero(total)
        else:
            cell = None
        data2.append([cat, prov, pkg, code, len(g["names"]), g["rows"],
                      clean_number(round(g["qty"], 4)), cell,
                      g["unmatched"], g["mismatch"], g["spec"]])
    headers2 = [("清单类别", 22), ("省份", 8), ("包号", 10), ("分包编号", 18),
                ("物料种类", 10), ("明细行数", 10), ("数量合计", 12),
                ("含税合计(万元)", 18),
                ("未匹配行数", 11), ("字母不一致行数", 13), ("规格变化行数", 12)]
    end2 = _write_table(ws2, 1, headers2, data2, wrap_cols={1},
                        number_formats={7: "General", 8: "0.000000"})
    # 说明：不加“合计行”，避免用户在 Excel 里整列求和时重复计算
    ws2.freeze_panes = "A2"

    # ---------------- 型号汇总 ----------------
    ws3 = wb.create_sheet("型号汇总")
    models: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for row in rows:
        if not row.matched:
            continue
        key = (row.hongben, row.guowang)
        m = models.setdefault(key, {"qty": 0.0, "amt": Decimal("0"), "pkg": set(),
                                    "mismatch": 0, "spec": 0})
        m["qty"] += row.quantity or 0.0
        amt = row.amount_inc_tax
        if amt is not None:
            m["amt"] += Decimal(str(amt))
        m["pkg"].add((row.source_name, row.package_name))
        if row.letters_mismatch:
            m["mismatch"] += 1
        if row.spec_mismatch:
            m["spec"] += 1
    data3 = [[hb, gw, round(m["qty"], 4), len(m["pkg"]),
              non_zero(float(m["amt"].quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)))
              if with_prices else None,
              "是" if m["mismatch"] else "",
              "是" if m["spec"] else ""]
             for (hb, gw), m in models.items()]
    data3.sort(key=lambda x: (x[5] != "是", x[6] != "是", x[0] or ""))
    headers3 = [("电子红本型号（江南型号）", 26), ("国网型号", 52), ("数量合计", 12),
                ("涉及包数", 10), ("含税合价(万元)", 16), ("字母不一致", 11), ("规格变化", 10)]
    _write_table(ws3, 1, headers3, data3, wrap_cols={2},
                 number_formats={3: "General", 5: "0.000000"})
    ws3.freeze_panes = "A2"

    # ---------------- 未匹配清单 ----------------
    ws4 = wb.create_sheet("未匹配清单")
    data4 = []
    for name, info in index.items():
        if info.matched:
            continue
        cands = (info.candidates + [None, None])[:2]
        cells = []
        for cnd in cands:
            if cnd:
                cells.append(f"{cnd['guowang']}  →  {cnd['hongben'] or '（无电子红本型号）'}")
            else:
                cells.append("")
        data4.append([
            name,
            info.count,
            round(info.quantity, 4),
            info.sources,
            cells[0],
            cells[1],
            "本程序“物料对照”页确认，或补入型号数据库",
        ])
    data4.sort(key=lambda x: -x[1])
    headers4 = [("物料名称（需人工确认）", 46), ("出现行数", 10), ("数量合计", 12),
                ("涉及省份", 14), ("候选1：国网型号 → 电子红本型号", 54),
                ("候选2：国网型号 → 电子红本型号", 54), ("处理建议", 26)]
    _write_table(ws4, 1, headers4, data4,
                 wrap_cols={1, 4, 5, 6, 7},
                 number_formats={3: "General"})
    ws4.freeze_panes = "A2"

    # ---------------- 说明（放在最后，避免默认打开） ----------------
    ws5 = wb.create_sheet("说明")
    ws5.column_dimensions["A"].width = 22
    ws5.column_dimensions["B"].width = 100
    n_mis_name = sum(1 for i in index.values() if i.mismatch)
    n_mis_row = sum(1 for r in rows if r.letters_mismatch)
    n_spec_name = sum(1 for i in index.values() if i.spec_mismatch)
    n_spec_row = sum(1 for r in rows if r.spec_mismatch)
    n_un_name = sum(1 for i in index.values() if not i.matched)
    n_un_row = sum(1 for r in rows if not r.matched)
    rows5 = [
        ("生成时间", time.strftime("%Y-%m-%d %H:%M:%S")),
        ("清单名称", scope or "全部清单"),
        ("型号数据库", db_path or "未指定"),
        ("导入清单", f"{len({r.source_name for r in rows})} 个文件，{len(rows)} 行"),
        ("物料名称", f"{len(index)} 种，其中未匹配 {sum(1 for i in index.values() if not i.matched)} 种"),
        ("需要核对", f"字母不一致 {n_mis_name} 种/{n_mis_row} 行，规格数字变化 {n_spec_name} 种/{n_spec_row} 行 —— 已整行标红"),
        ("未匹配", f"{n_un_name} 种/{n_un_row} 行 —— 红色加粗字，见“未匹配清单”"),
        ("说明", "“国网型号”为招标清单物料名称对应的国网标准型号；“电子红本型号（江南型号）”为江南电缆内部型号，便于报价与排产。"),
        ("说明", "「报价明细」为核对版：序号／省份／包号／分包编号／清单类别／技术规范书ID／物料名称（国网型号）／电子红本型号（江南型号）／单位／数量／红本价(万元)／未含税单价(万元)／税率%／含税合价(万元)／含税单价(万元)／状态。"),
        ("说明", "红字行：① 国网型号与电子红本型号的“英文字母型号”不一致（如 国网 JKTRYJ → 江南 JKYJ）；② 转换后“规格数字”发生变化（如 国网 150/95 4+1芯 → 江南 4*150+1*70，零线 95→70）。都需要按技术规范书核对后再报价。"),
        ("说明", "红本价格表里的单价默认按**含税**处理：含税单价 = 红本价（经出厂价调整、报价调整后）；未含税单价 = 含税单价 ÷ (1+税率)，保留 6 位小数；含税合价 = 含税单价 × 数量。"),
        ("说明", "红本价格匹配：先找完全相同型号；没有时去掉阻燃/耐火代号（如 NH-YJV22 与 N-YJV22、ZC-YJV22），按最接近的一条作为参考价，导入时会列出明细供核对。"),
        ("说明", "正文按包交替加浅色底纹（包1 白、包2 淡橙、包3 白……），只为便于看清分包，不影响数据。"),
        ("说明", "「按包汇总」的含税合计 = 该包各行“含税合价”的直接相加（逐行四舍五入到 6 位后求和）。"),
    ]
    for i, (k, v) in enumerate(rows5, start=1):
        a = ws5.cell(row=i, column=1, value=k)
        b = ws5.cell(row=i, column=2, value=v)
        a.font = FONT_BOLD
        a.border = BORDER_ALL
        b.font = FONT_BODY
        b.alignment = ALIGN_WRAP
        b.border = BORDER_ALL
        lines = max(1, -(-_text_width_units(v) // 96))
        ws5.row_dimensions[i].height = 16 * lines + 4

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


# --------------------------------------------------------------------------------------
# 红本价格（江南报价单）导入
# --------------------------------------------------------------------------------------

PRICE_KEY_CLEAN = re.compile(r"[\s\u3000]+")
VOLTAGE_TOKEN = re.compile(r"\d+(?:\.\d+)?(?:/\d+(?:\.\d+)?)?\s*K?V", re.IGNORECASE)


def price_key(text: Any) -> str:
    """型号比对的归一化：全角转半角、去空格、统一乘号、大写。"""
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = s.upper().replace("×", "*").replace("✕", "*").replace("X*", "*")
    s = PRICE_KEY_CLEAN.sub("", s)
    return s.replace("－", "-").replace("—", "-")


def price_key_no_voltage(text: Any) -> str:
    """去掉电压段后再归一化，用于“型号+规格”对不上电压写法时的兜底匹配。"""
    s = VOLTAGE_TOKEN.sub("", str(text or ""))
    return price_key(s).replace("-", "")


def _read_any_table(path: str) -> List[List[Any]]:
    """读表格（.xlsx/.xlsm 用 openpyxl，.xls 用自带的 xls_reader），返回行数最多的表。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = load_workbook(path, data_only=True)
        try:
            best: List[List[Any]] = []
            for ws in wb.worksheets:
                grid: List[List[Any]] = []
                empty_run = 0
                for row in ws.iter_rows(values_only=True):
                    if all(c is None or str(c).strip() == "" for c in row):
                        empty_run += 1
                        if empty_run >= 30:
                            break     # 连续空白行就停，避免被“格式撑大”的空行拖慢
                        continue
                    empty_run = 0
                    grid.append(list(row))
                if len(grid) > len(best):
                    best = grid
            return best
        finally:
            wb.close()
    if ext == ".xls":
        try:
            from xls_reader import read_xls
        except ImportError:  # 独立运行 core 时
            import importlib
            read_xls = importlib.import_module("xls_reader").read_xls
        sheets = read_xls(path)
        best = max(sheets.values(), key=len) if sheets else []
        return best
    raise QuoteReadError(f"不支持的价格文件格式：{ext}（请用 .xls 或 .xlsx）")


@dataclass
class PriceEntry:
    model: str
    spec: str
    voltage: str
    unit: str
    price: Optional[float]      # 原始单价
    excel_row: int
    key: str = ""
    key_loose: str = ""
    price_in_wan: bool = False  # 表里单价是不是已经是“万元”
    price_taxed: bool = False   # 表里是含税价（需要换算回未含税）

    @property
    def display(self) -> str:
        parts = [self.model]
        if self.spec:
            parts.append(self.spec)
        return " ".join(p for p in parts if p)


def _price_header_info(text: str) -> Tuple[bool, bool]:
    """从单价列表头判断：（是不是万元, 是不是含税价）。

    江南的报价单一般写“单价(元)”，没写含税/未含税——按**含税**处理（备注里也写了含税）。
    """
    t = text or ""
    in_wan = "万元" in t
    if ("含税" not in t) and ("不含税" not in t):
        taxed = True                      # 无标注 → 默认含税
    else:
        taxed = ("含税" in t) and ("未含税" not in t) and ("不含税" not in t)
    return in_wan, taxed


FLAME_PREFIX_RE = re.compile(
    r"^(?:(?:WDZAN|WDZBN|WDZCN|WDZA|WDZB|WDZC|WDZN|WDZ|ZBN|ZAN|ZCN|ZB1|ZA1|ZC|ZA|ZB|ZR|NH|N|Z)[-\s]?)+",
    re.I)


def _leading_code(text: Any) -> str:
    """取型号最前面的英文字母代号：NH-YJV22… → NH；N-YJV22… → N；ZC-YJV22… → ZC。"""
    m = re.match(r"^([A-Za-z]+)", str(text or "").strip())
    return m.group(1).upper() if m else ""


def price_key_core(text: Any) -> str:
    """把“阻燃/耐火代号”去掉后的型号 key，用于价格表的兜底匹配。

    例：NH-YJV22 4*95+1*50 与 ZC-YJV22 4*95+1*50 → 都变成 YJV224*95+1*50
    """
    k = price_key(text).replace("-", "")
    k = FLAME_PREFIX_RE.sub("", k)
    k = VOLTAGE_TOKEN.sub("", k)
    return k.replace("-", "")


def read_price_workbook(path: str) -> Dict[str, Any]:
    """读取“红本单价”，返回 {'entries': [...], 'unit': 'KM', 'header_row': n}。

    兼容两种常见写法：
      ① 型号 + 规格 + 单价(元)               —— 如 红本单价_2026-11-20.xls
      ② 型号规格（合成一列）+ 未含税单价/万元 —— 如 红本.xlsx
    单价单位（元/万元）、含税与否都按表头文字自动识别。
    """
    rows = _read_any_table(path)
    if not rows:
        raise QuoteReadError("价格表是空的")

    header_idx = None
    cols: Dict[str, int] = {}
    for i, row in enumerate(rows[:40]):
        texts = [normalize_name(c) if c is not None else "" for c in row]
        if not texts:
            continue
        has_price = any("单价" in t for t in texts)
        has_model = any("型号" in t for t in texts)
        has_spec = any("规格" in t for t in texts)
        if not (has_price and (has_model or has_spec)):
            continue
        header_idx = i
        for j, t in enumerate(texts):
            if not t:
                continue
            if "单价" in t and "price" not in cols:
                cols["price"] = j
            elif "型号规格" in t or "规格型号" in t:
                cols.setdefault("combined", j)
            elif "规格" in t and "spec" not in cols:
                cols["spec"] = j
            elif "电压" in t and "voltage" not in cols:
                cols["voltage"] = j
            elif "单位" in t and "unit" not in cols:
                cols["unit"] = j
            elif ("型号" in t or "名称" in t) and "model" not in cols:
                cols["model"] = j
        # 只有“型号规格”这种合成列时，把它当作完整型号
        if "combined" in cols:
            cols.pop("model", None)
            cols.pop("spec", None)
            cols["spec"] = cols.pop("combined")
        break
    if header_idx is None or "price" not in cols or ("model" not in cols and "spec" not in cols):
        raise QuoteReadError("没找到价格表的表头（需要“型号/规格/单价”，或“型号规格 + 单价”）")

    price_header = ""
    if "price" in cols:
        idx = cols["price"]
        if idx < len(rows[header_idx]) and rows[header_idx][idx] is not None:
            price_header = str(rows[header_idx][idx])
    in_wan, taxed = _price_header_info(price_header)

    unit = ""
    raw: List[Tuple[str, str, str, str, float, int]] = []
    for r in range(header_idx + 1, len(rows)):
        row = rows[r]

        def cell(name: str) -> Any:
            idx = cols.get(name)
            if idx is None or idx >= len(row):
                return None
            return row[idx]

        model = str(cell("model") or "").strip()
        spec = str(cell("spec") or "").strip()
        price = to_number(cell("price"))
        if not model and not spec:
            continue
        if price is None:
            continue
        # 跳过“合计/备注”之类的行
        if is_noise_row(model) and not spec:
            continue
        if spec and is_noise_row(spec) and not model:
            continue
        voltage = str(cell("voltage") or "").strip()
        u = str(cell("unit") or "").strip()
        if u and not unit:
            unit = u
        raw.append((model, spec, voltage, u, price, r + 1))

    if not raw:
        raise QuoteReadError("价格表里没有读到有效数据行")

    # 表头没写单位时，按数量级猜：电缆单价一般 万元 0.5~500，元 5000~2000000
    if not in_wan and "万元" not in price_header:
        vals = sorted(x[4] for x in raw if x[4] and x[4] > 0)
        if vals:
            median = vals[len(vals) // 2]
            if median <= 1000:
                in_wan = True

    entries: List[PriceEntry] = []
    for model, spec, voltage, u, price, excel_row in raw:
        full = " ".join(x for x in (model, spec) if x)
        entries.append(PriceEntry(
            model=model, spec=spec, voltage=voltage, unit=u, price=price,
            excel_row=excel_row,
            key=price_key(full),
            key_loose=price_key_no_voltage(full),
            price_in_wan=in_wan,
            price_taxed=taxed,
        ))
    return {"entries": entries, "unit": unit, "header_row": header_idx + 1,
            "price_header": price_header, "price_in_wan": in_wan, "price_taxed": taxed}


def apply_price_entries(rows: List[QuoteRow], entries: List[PriceEntry],
                        *, default_tax: Optional[float] = 13.0,
                        cost_pct: float = 0.0, cost_delta: float = 0.0,
                        quote_pct: float = 0.0, quote_delta: float = 0.0,
                        quote_pct_al: Optional[float] = None,
                        quote_delta_al: Optional[float] = None) -> Dict[str, Any]:
    """把红本单价匹配到各行：先换算成红本价，再走“出厂价调整 → 报价调整”得到最终未含税单价。"""
    exact: Dict[str, PriceEntry] = {}
    loose: Dict[str, PriceEntry] = {}
    core_map: Dict[str, List[PriceEntry]] = {}
    for e in entries:
        exact.setdefault(e.key, e)
        loose.setdefault(e.key_loose, e)
        core_map.setdefault(price_key_core(e.key), []).append(e)

    tax = float(default_tax) if default_tax is not None else 13.0
    matched_rows = 0
    matched_names = set()
    unmatched_rows = 0
    unmatched_names = {}
    ref_rows = 0
    ref_names: set = set()
    for row in rows:
        if not row.matched or not row.hongben:
            unmatched_rows += 1
            name = row.material_name
            unmatched_names[name] = unmatched_names.get(name, 0) + 1
            continue
        key = price_key(row.hongben)
        entry = exact.get(key) or loose.get(price_key_no_voltage(row.hongben))
        is_reference = False
        if entry is None:
            # 兜底：去掉阻燃/耐火代号后再比，优先选“前缀代号最接近”的那条
            cands = [c for c in (core_map.get(price_key_core(row.hongben)) or [])
                     if c.price is not None]
            if cands:
                code = _leading_code(row.hongben)
                same = [c for c in cands if _leading_code(c.model) == code]
                like = [c for c in cands
                        if _leading_code(c.model).startswith(code)
                        or code.startswith(_leading_code(c.model))]
                prices = {c.price for c in cands}
                if same:
                    entry = same[0]
                    is_reference = True
                elif like:
                    entry = like[0]
                    is_reference = True
                elif len(prices) == 1:
                    entry = cands[0]
                    is_reference = True
        if entry is None or entry.price is None:
            unmatched_rows += 1
            unmatched_names[row.material_name] = unmatched_names.get(row.material_name, 0) + 1
            continue
        value = float(entry.price)
        wan = value if entry.price_in_wan else value / 10000.0
        # 统一成“含税”口径：表里是未含税就先×(1+税率)
        inc = wan if entry.price_taxed else wan * (1 + tax / 100.0)
        row.base_price = round6(inc)
        qp, qd = _quote_params_for(row, quote_pct, quote_delta, quote_pct_al, quote_delta_al)
        cost, untaxed, inc = price_adjust_chain(row.base_price, tax, cost_pct, cost_delta,
                                                qp, qd)
        row.cost_price = cost
        row.price = untaxed
        row.price_inc = inc
        if default_tax is not None:
            row.tax_rate = tax
        matched_rows += 1
        matched_names.add(row.material_name)
        if is_reference:
            ref_rows += 1
            ref_names.add(f"{row.hongben}  ←参考  {entry.model} {entry.spec}".strip())

    return {
        "entries": len(entries),
        "matched_rows": matched_rows,
        "matched_names": len(matched_names),
        "unmatched_rows": unmatched_rows,
        "unmatched_names": unmatched_names,
        "price_in_wan": entries[0].price_in_wan if entries else False,
        "price_taxed": entries[0].price_taxed if entries else False,
        "reference_rows": ref_rows,
        "reference_names": sorted(ref_names),
    }


def mul6(a: Optional[float], b: Optional[float]) -> Optional[float]:
    """十进制乘法后四舍五入到 6 位（与 Excel ROUND(a*b,6) 一致）。"""
    if a is None or b is None:
        return None
    return float((Decimal(str(float(a))) * Decimal(str(float(b))))
                 .quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def div6(a: Optional[float], b: Optional[float]) -> Optional[float]:
    """十进制除法后四舍五入到 6 位（与 Excel ROUND(a/b,6) 一致）。

    用 Decimal 做除法，避免二进制浮点误差让 x.xxxxxx5 这类边界值舍错方向。
    """
    if a is None or b in (None, 0):
        return None
    return float((Decimal(str(float(a))) / Decimal(str(float(b))))
                 .quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def amount_from_untaxed(price_ex: Optional[float], tax: Optional[float],
                        qty: Optional[float]) -> Optional[float]:
    """含税合价 = ROUND(未含税单价 × (1+税率/100) × 数量, 6)。

    不用“含税单价 × 数量”，避免含税单价先四舍五入造成的二次误差。
    """
    if price_ex is None or qty is None:
        return None
    value = (Decimal(str(float(price_ex)))
             * (1 + Decimal(str(float(tax or 0))) / 100)
             * Decimal(str(float(qty))))
    return float(value.quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))


def price_adjust_chain(base_inc: float, tax: float = 13.0, cost_pct: float = 0.0,
                       cost_delta: float = 0.0, quote_pct: float = 0.0,
                       quote_delta: float = 0.0) -> Tuple[float, float, float]:
    """红本价 × 出厂调整比例 × 报价调整比例 ÷ (1+税率) = 未含税单价（只在最后取 6 位）。

    中间过程（红本价下浮、报价比例）**不做四舍五入**，只在最后一步把未含税单价
    四舍五入到 6 位；含税单价 = ROUND(未含税单价 × (1+税率), 6)。
    返回（出厂价, 未含税单价, 含税单价）。
    """
    q = Decimal("0.000001")
    d = lambda v: Decimal(str(float(v)))
    if not tax:
        tax = DEFAULT_TAX
    factor = 1 + d(tax) / 100
    # 出厂价、报价：全程高精度，不取整
    cost = d(base_inc) * (1 + d(cost_pct) / 100) + d(cost_delta)
    quote = cost * (1 + d(quote_pct) / 100) + d(quote_delta)
    # 只在最后对未含税单价取 6 位（四舍五入）
    untaxed = max((quote / factor).quantize(q, rounding=ROUND_HALF_UP), Decimal("0"))
    inc = (untaxed * factor).quantize(q, rounding=ROUND_HALF_UP)
    return (float(cost.quantize(q, rounding=ROUND_HALF_UP)), float(untaxed), float(inc))


def _quote_params_for(row: "QuoteRow", quote_pct: float, quote_delta: float,
                      quote_pct_al: Optional[float],
                      quote_delta_al: Optional[float]) -> Tuple[float, float]:
    """铝电缆用“报价铝”的参数，其余用“报价铜”。没设铝参数时两者相同。"""
    if quote_pct_al is None and quote_delta_al is None:
        return quote_pct, quote_delta
    if row_conductor(row) == "铝":
        return (quote_pct if quote_pct_al is None else quote_pct_al,
                quote_delta if quote_delta_al is None else quote_delta_al)
    return quote_pct, quote_delta


def apply_price_adjust(rows: List[QuoteRow], *, cost_pct: float = 0.0, cost_delta: float = 0.0,
                       quote_pct: float = 0.0, quote_delta: float = 0.0,
                       quote_pct_al: Optional[float] = None,
                       quote_delta_al: Optional[float] = None) -> Dict[str, Any]:
    """按“出厂价调整 + 报价调整”重算所有行的单价（只影响有红本价的行）。

    红本价、出厂价、调整后的报价都是**含税**口径；最终未含税单价 = 含税单价 ÷ (1+税率)。
    """
    n = 0
    for row in rows:
        if row.base_price is None:
            continue
        tax = row.tax or 0.0
        qp, qd = _quote_params_for(row, quote_pct, quote_delta, quote_pct_al, quote_delta_al)
        cost, untaxed, inc = price_adjust_chain(row.base_price, tax, cost_pct, cost_delta,
                                                qp, qd)
        row.cost_price = cost              # 出厂价（未含税，万元）
        row.price = untaxed                # 未含税单价（万元）
        row.price_inc = inc                # 含税单价（万元）
        n += 1
    return {"rows": n, "cost_pct": cost_pct, "cost_delta": cost_delta,
            "quote_pct": quote_pct, "quote_delta": quote_delta}


def clear_prices(rows: List[QuoteRow]) -> int:
    n = 0
    for row in rows:
        if row.price is not None or row.tax_rate is not None or row.base_price is not None:
            n += 1
        row.price = None
        row.price_inc = None
        row.cost_price = None
        row.base_price = None
        row.tax_rate = None
    return n


# --------------------------------------------------------------------------------------
# 导出：每个清单一个汇总工作簿，文件名 = 物资名称-省份
# --------------------------------------------------------------------------------------

def list_file_base_name(rows: List[QuoteRow]) -> str:
    """一个清单的显示名，如 '1kV架空绝缘导线-重庆'、'货物-江苏'。"""
    if not rows:
        return "报价清单"
    first = rows[0]
    cat = first.file_label or first.category
    prov = first.province
    if cat and prov:
        return f"{cat}-{prov}"
    return cat or first.source_name


def export_summary_per_file(rows: List[QuoteRow], index: Dict[str, NameInfo], out_dir: str,
                            *, db_path: str = "", with_prices: bool = False,
                            progress: Optional[Any] = None,
                            warnings: Optional[List[str]] = None,
                            cost_pct: float = 0.0, cost_delta: float = 0.0,
                            quote_pct: float = 0.0, quote_delta: float = 0.0,
                            quote_pct_al: Optional[float] = None,
                            quote_delta_al: Optional[float] = None,
                            formulas: bool = True) -> List[str]:
    """每个源清单导出一个工作簿，文件名直接用“物资名称-省份”，如 1kV架空绝缘导线-重庆.xlsx。"""
    os.makedirs(out_dir, exist_ok=True)
    groups: Dict[str, List[QuoteRow]] = {}
    for row in rows:
        groups.setdefault(row.source_path, []).append(row)
    produced: List[str] = []
    used: set = set()
    total = len(groups)
    for done, (src, items) in enumerate(groups.items(), start=1):
        base = list_file_base_name(items)
        path = os.path.join(out_dir, f"{base}.xlsx")
        n = 2
        while path.lower() in used:
            path = os.path.join(out_dir, f"{base}_{n}.xlsx")
            n += 1
        used.add(path.lower())
        names = {r.material_name for r in items}
        sub_index = {k: v for k, v in index.items() if k in names}
        export_summary(items, sub_index, path, db_path=db_path,
                       with_prices=with_prices, scope=base,
                       cost_pct=cost_pct, cost_delta=cost_delta,
                       quote_pct=quote_pct, quote_delta=quote_delta,
                       quote_pct_al=quote_pct_al, quote_delta_al=quote_delta_al,
                       formulas=formulas)
        produced.append(path)
        if progress:
            try:
                progress(done, total, os.path.basename(path))
            except Exception:
                pass
    if warnings is not None and not produced:
        warnings.append("没有可导出的清单数据。")
    return produced


# --------------------------------------------------------------------------------------
# 导出：可回传的模板副本（价格回填）
# --------------------------------------------------------------------------------------

def export_template_copies(rows: List[QuoteRow], out_dir: str, *,
                           write_prices: bool = True,
                           append_columns: bool = False,
                           convert_numbers: bool = True,
                           suffix: str = "",
                           progress: Optional[Any] = None,
                           warnings: Optional[List[str]] = None) -> List[str]:
    """为每个源清单生成模板副本：原列不变，价格回填到对应单元格。

    convert_numbers=True（默认）：把“数量”以及本次写入的单价/税率/合价单元格
    从文本格式（@）转成常规数字格式，Excel 里可直接参与计算。
    append_columns=True 时在表尾追加“国网型号 / 电子红本型号”两列（内部核对用，
    官方回传前需删除）。

    安全措施：写价前逐行核对“物料名称”是否仍是导入时的那一条、并按表内当前数量
    重新计算合价；导入后源清单被改动（插行/删行/改物料）而没重新导入时，跳过该行
    并写入 warnings，绝不会把价格写到别的物料行上。
    """
    os.makedirs(out_dir, exist_ok=True)
    by_source: Dict[str, List[QuoteRow]] = {}
    for row in rows:
        by_source.setdefault(row.source_path, []).append(row)

    produced: List[str] = []
    used_dst: set = set()
    total = len(by_source)
    for done, (src, items) in enumerate(by_source.items(), start=1):
        if not os.path.exists(src):
            if warnings is not None:
                warnings.append(f"源清单已不存在，跳过：{os.path.basename(src)}")
            continue
        base = list_file_base_name(items)   # 如 1kV架空绝缘导线-重庆
        dst = os.path.join(out_dir, f"{base}{suffix}.xlsx")
        n = 2
        while dst.lower() in used_dst:
            dst = os.path.join(out_dir, f"{base}{suffix}_{n}.xlsx")
            n += 1
        used_dst.add(dst.lower())
        shutil.copy2(src, dst)

        wb = load_workbook(dst)
        skipped = 0
        try:
            by_sheet: Dict[str, List[QuoteRow]] = {}
            for row in items:
                by_sheet.setdefault(row.sheet, []).append(row)
            for sheet_name, sheet_rows in by_sheet.items():
                if sheet_name not in wb.sheetnames:
                    continue
                ws = wb[sheet_name]
                colmap = sheet_rows[0].col_index
                header_row = sheet_rows[0].header_row
                name_col = colmap.get("物料名称")
                qty_col = colmap.get("数量")

                gw_col = hb_col = None
                if append_columns:
                    gw_col = (ws.max_column or 0) + 1
                    hb_col = gw_col + 1
                    style_src = ws.cell(row=header_row, column=1)
                    for cidx, title in ((gw_col, "国网型号"), (hb_col, "电子红本型号")):
                        head = ws.cell(row=header_row, column=cidx, value=title)
                        head.number_format = "@"
                        head.font = copy(style_src.font)
                        head.fill = copy(style_src.fill)
                        head.alignment = copy(style_src.alignment)
                        head.border = copy(style_src.border)
                        ws.column_dimensions[get_column_letter(cidx)].width = (
                            46 if cidx == gw_col else 24)

                for row in sheet_rows:
                    # 行号校验：该行当前是否还是同一条物料
                    if name_col:
                        cur = ws.cell(row=row.excel_row, column=name_col).value
                        if cur is None or str(cur).strip() != row.material_name.strip():
                            skipped += 1
                            continue
                    # 数量：表里是文本数字时转成常规数字格式，方便 Excel 直接计算
                    qty = row.quantity
                    if qty_col:
                        now_qty = to_number(ws.cell(row=row.excel_row, column=qty_col).value)
                        if now_qty is not None:
                            qty = now_qty
                        if convert_numbers and qty is not None:
                            cell = ws.cell(row=row.excel_row, column=qty_col)
                            cell.value = (int(qty) if float(qty).is_integer() else float(qty))
                            cell.number_format = "General"
                    if write_prices and row.price is not None:
                        tax = row.tax if row.tax_rate is not None else to_number(
                            row.values.get("税率（%）")) or 0.0
                        price = row.price
                        price_inc = price * (1 + tax / 100.0)
                        for std, value in (
                            ("未含税单价(万)", price),
                            ("税率（%）", tax if row.tax_rate is not None else None),
                            ("含税单价(万)", price_inc),
                            ("未含税合价(万)", None if qty is None else price * qty),
                            ("含税合价(万)", None if qty is None else price_inc * qty),
                        ):
                            cidx = colmap.get(std)
                            if cidx is None or value is None:
                                continue
                            cell = ws.cell(row=row.excel_row, column=cidx)
                            if convert_numbers:
                                cell.value = float(value)
                                cell.number_format = "General"
                            else:
                                cell.value = fmt_num(value)
                                cell.number_format = "@"
                    if append_columns:
                        for cidx, text in ((gw_col, row.guowang), (hb_col, row.hongben)):
                            body = ws.cell(row=row.excel_row, column=cidx, value=text)
                            body.number_format = "@"
            wb.save(dst)
        finally:
            wb.close()
        produced.append(dst)
        if skipped and warnings is not None:
            warnings.append(
                f"{base}：有 {skipped} 行在导入后已变化（行号/物料对不上），已跳过写价，"
                f"请重新导入该清单后再导出")
        if progress:
            try:
                progress(done, total, os.path.basename(dst))
            except Exception:
                pass
    return produced


# --------------------------------------------------------------------------------------
# 导出：型号补录清单（可直接粘贴进型号数据库）
# --------------------------------------------------------------------------------------

def export_db_supplement(index: Dict[str, NameInfo], db: ModelDatabase, out_path: str) -> Optional[str]:
    """把“型号数据库里没有、但人工确认过”的对应关系导出成 3 列，便于粘贴扩充数据库。

    列结构与《国网型号 转 江南型号.xlsx》的“型号数据库”一致：名称 / 国网型号 / 电子红本型号。
    """
    items: List[List[str]] = []
    for name, info in index.items():
        if not info.matched:
            continue
        if normalize_name(name) in db._by_norm:
            continue  # 数据库里已有，无需补录
        category = ""
        for entry in db.entries:
            if entry["norm"] == normalize_name(info.guowang):
                category = entry["category"]
                break
        items.append([category or "手工补充", info.guowang, info.hongben, name])
    if not items:
        return None
    items.sort(key=lambda x: (x[0], x[1]))
    wb = Workbook()
    ws = wb.active
    ws.title = "型号数据库"
    headers = [("名称", 16), ("国网型号", 56), ("电子红本型号", 26), ("原物料名称（参考，粘贴后可删）", 50)]
    _write_table(ws, 1, headers, items, wrap_cols={2, 4})
    ws.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


# --------------------------------------------------------------------------------------
# 批量（命令行）转换
# --------------------------------------------------------------------------------------

def batch_convert(source_dir: str, out_dir: str, db_path: str, *,
                  user_map_path: str = "", write_prices: bool = True,
                  append_columns: bool = False,
                  convert_numbers: bool = True,
                  with_prices: bool = False) -> Dict[str, Any]:
    """无界面批量转换：读取目录下所有报价清单 → 匹配 → 导出。"""
    db = ModelDatabase()
    count = db.load(db_path)
    if user_map_path:
        db.load_user_map(user_map_path)
    rows, errors = read_quote_folder(source_dir)
    index = build_name_index(rows, db)
    apply_index(rows, index)
    os.makedirs(out_dir, exist_ok=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    warnings: List[str] = []
    # 每个清单一个汇总工作簿，文件名 = 物资名称-省份
    summaries = export_summary_per_file(rows, index, out_dir,
                                        db_path=db_path, with_prices=with_prices)
    copies: List[str] = []   # 可回传模板副本已不再默认导出
    supplement = export_db_supplement(index, db,
                                      os.path.join(out_dir, "型号补录清单.xlsx"))
    return {
        "db_entries": count,
        "files": len({r.source_name for r in rows}),
        "rows": len(rows),
        "names": len(index),
        "unmatched_names": sum(1 for i in index.values() if not i.matched),
        "unmatched_rows": sum(1 for r in rows if not r.matched),
        "summaries": summaries,
        "copies": copies,
        "supplement": supplement or "",
        "errors": errors,
        "warnings": warnings,
    }







