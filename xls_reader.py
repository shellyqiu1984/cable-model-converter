# -*- coding: utf-8 -*-
"""
xls_reader.py —— 纯 Python 读取 Excel 97-2003（.xls / BIFF8）文件

为什么自带：程序运行环境不保证装有 xlrd / Excel COM，而国网下发的“红本单价”
等文件常是 .xls。本模块只依赖标准库，解析 OLE2 复合文档 + BIFF8 记录，
支持常见的字符串(SST/LABEL)、数字(NUMBER/RK/MULRK)、公式缓存值(FORMULA)。

用法：
    from xls_reader import read_xls
    sheets = read_xls("红本单价.xls")     # {工作表名: [[单元格值, ...], ...]}
"""

from __future__ import annotations

import struct
from typing import Any, Dict, List, Optional, Tuple


class XlsError(Exception):
    """无法解析的 .xls 文件。"""


# --------------------------------------------------------------------------------------
# OLE2 / 复合文档
# --------------------------------------------------------------------------------------

CFB_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
FATSECT = 0xFFFFFFFD
DIFSECT = 0xFFFFFFFC


def _read_cfb_streams(data: bytes) -> Dict[str, bytes]:
    """解析复合文档，返回 {流名称: 字节}。"""
    if len(data) < 512 or data[:8] != CFB_MAGIC:
        raise XlsError("不是 Excel 97-2003（.xls）文件")
    sector_shift = struct.unpack_from("<H", data, 30)[0]
    mini_shift = struct.unpack_from("<H", data, 32)[0]
    if sector_shift not in (9, 12):
        raise XlsError("不支持的扇区大小")
    sector_size = 1 << sector_shift
    mini_size = 1 << mini_shift

    num_fat = struct.unpack_from("<I", data, 44)[0]
    dir_start = struct.unpack_from("<I", data, 48)[0]
    mini_cutoff = struct.unpack_from("<I", data, 56)[0]
    minifat_start = struct.unpack_from("<I", data, 60)[0]
    difat_start = struct.unpack_from("<I", data, 68)[0]
    num_difat = struct.unpack_from("<I", data, 72)[0]

    def sector_offset(sec: int) -> int:
        return 512 + sec * sector_size

    def read_sector(sec: int) -> bytes:
        off = sector_offset(sec)
        return data[off:off + sector_size]

    # DIFAT：头里 109 项，其余在 DIFAT 扇区链里
    difat = list(struct.unpack_from("<109I", data, 76))
    sec = difat_start
    guard = 0
    while sec not in (ENDOFCHAIN, FREESECT) and guard <= num_difat + 1:
        block = read_sector(sec)
        entries = struct.unpack_from("<%dI" % (len(block) // 4), block, 0)
        difat.extend(entries[:-1])
        sec = entries[-1]
        guard += 1

    fat: List[int] = []
    for s in difat[:num_fat]:
        if s >= 0xFFFFFFFA:
            continue
        block = read_sector(s)
        fat.extend(struct.unpack_from("<%dI" % (len(block) // 4), block, 0))

    def chain(start: int, limit: int = 1000000) -> List[int]:
        out: List[int] = []
        s = start
        while s not in (ENDOFCHAIN, FREESECT) and len(out) < limit:
            out.append(s)
            if s >= len(fat):
                break
            s = fat[s]
        return out

    def read_chain(start: int, size: Optional[int] = None) -> bytes:
        buf = bytearray()
        for s in chain(start):
            buf += read_sector(s)
        return bytes(buf if size is None else buf[:size])

    dir_data = read_chain(dir_start)
    entries: List[Tuple[str, int, int, int]] = []
    for i in range(0, len(dir_data) - 127, 128):
        e = dir_data[i:i + 128]
        name_len = struct.unpack_from("<H", e, 64)[0]
        name = e[:max(name_len - 2, 0)].decode("utf-16-le", "ignore")
        etype = e[66]
        start = struct.unpack_from("<I", e, 116)[0]
        size = struct.unpack_from("<Q", e, 120)[0]
        entries.append((name, etype, start, size))
    if not entries:
        raise XlsError("复合文档目录为空")

    root = entries[0]
    mini_stream = read_chain(root[2]) if root[2] < 0xFFFFFFFA else b""

    minifat: List[int] = []
    if minifat_start < 0xFFFFFFFA:
        mf = read_chain(minifat_start)
        minifat = list(struct.unpack_from("<%dI" % (len(mf) // 4), mf, 0))

    def stream_data(start: int, size: int) -> bytes:
        if size < mini_cutoff:
            out = bytearray()
            s = start
            guard2 = 0
            while s not in (ENDOFCHAIN, FREESECT) and guard2 < 1000000:
                out += mini_stream[s * mini_size:(s + 1) * mini_size]
                if s >= len(minifat):
                    break
                s = minifat[s]
                guard2 += 1
            return bytes(out[:size])
        return read_chain(start, size)

    streams: Dict[str, bytes] = {}
    for name, etype, start, size in entries:
        if etype == 2 and size > 0:
            try:
                streams[name] = stream_data(start, size)
            except Exception:
                continue
    return streams


# --------------------------------------------------------------------------------------
# BIFF8 记录解析
# --------------------------------------------------------------------------------------

def _unpack_rk(rk: int) -> float:
    if rk & 0x02:
        val = rk >> 2
        if rk & 0x80000000:
            val = (rk >> 2) - (1 << 30)
        value = float(val)
    else:
        value = struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
    if rk & 0x01:
        value /= 100.0
    return value


def _read_unistr(data: bytes, pos: int) -> Tuple[str, int]:
    """BIFF8 短字符串（XLUnicodeString，2 字节长度）。"""
    cch = struct.unpack_from("<H", data, pos)[0]
    pos += 2
    grbit = data[pos]
    pos += 1
    rich = grbit & 0x08
    far = grbit & 0x04
    nrich = 0
    cbext = 0
    if rich:
        nrich = struct.unpack_from("<H", data, pos)[0]
        pos += 2
    if far:
        cbext = struct.unpack_from("<I", data, pos)[0]
        pos += 4
    if grbit & 0x01:
        text = data[pos:pos + cch * 2].decode("utf-16-le", "ignore")
        pos += cch * 2
    else:
        text = data[pos:pos + cch].decode("latin-1", "ignore")
        pos += cch
    pos += 4 * nrich + cbext
    return text, pos


class _SstRef:
    """占位：LABELSST 引用共享字符串表的下标。"""

    __slots__ = ("idx",)

    def __init__(self, idx: int):
        self.idx = idx


class _SSTReader:
    """共享字符串表：可能在多个 CONTINUE 记录里被切断。"""

    def __init__(self, segments: List[bytes]):
        self.segs = [s for s in segments]
        self.seg = 0
        self.pos = 0

    def _ensure(self) -> None:
        while self.seg < len(self.segs) and self.pos >= len(self.segs[self.seg]):
            self.seg += 1
            self.pos = 0

    def read(self, n: int) -> bytes:
        out = bytearray()
        while n > 0:
            self._ensure()
            if self.seg >= len(self.segs):
                raise XlsError("字符串表数据不完整")
            avail = len(self.segs[self.seg]) - self.pos
            take = min(n, avail)
            out += self.segs[self.seg][self.pos:self.pos + take]
            self.pos += take
            n -= take
        return bytes(out)

    def read_string(self) -> str:
        cch = struct.unpack("<H", self.read(2))[0]
        grbit = self.read(1)[0]
        rich = grbit & 0x08
        far = grbit & 0x04
        compressed = not (grbit & 0x01)
        nrich = struct.unpack("<H", self.read(2))[0] if rich else 0
        cbext = struct.unpack("<I", self.read(4))[0] if far else 0

        parts: List[str] = []
        remaining = cch
        while remaining > 0:
            self._ensure()
            if self.seg >= len(self.segs):
                raise XlsError("字符串表数据不完整")
            avail = len(self.segs[self.seg]) - self.pos
            if compressed:
                take = min(remaining, avail)
                parts.append(self.segs[self.seg][self.pos:self.pos + take]
                             .decode("latin-1", "ignore"))
                self.pos += take
                remaining -= take
            else:
                take = min(remaining, avail // 2)
                parts.append(self.segs[self.seg][self.pos:self.pos + take * 2]
                             .decode("utf-16-le", "ignore"))
                self.pos += take * 2
                remaining -= take
            if remaining > 0:
                # 字符串跨到下一个 CONTINUE：首字节是新的压缩标志
                self.seg += 1
                self.pos = 0
                if self.seg >= len(self.segs):
                    raise XlsError("字符串表数据不完整")
                grbit2 = self.segs[self.seg][self.pos]
                self.pos += 1
                compressed = not (grbit2 & 0x01)

        if rich:
            self.read(4 * nrich)
        if far:
            self.read(cbext)
        return "".join(parts)


def _parse_biff(workbook: bytes) -> Dict[str, List[List[Any]]]:
    sheets: List[Tuple[str, int]] = []
    # 第一遍：读出所有 BOUNDSHEET，建立偏移 → 名称
    pos = 0
    while pos + 4 <= len(workbook):
        rec, ln = struct.unpack_from("<HH", workbook, pos)
        body = workbook[pos + 4:pos + 4 + ln]
        nxt = pos + 4 + ln
        if rec == 0x0085 and len(body) >= 8:  # BOUNDSHEET
            offset = struct.unpack_from("<I", body, 0)[0]
            cch = body[6]
            grbit = body[7]
            try:
                if grbit & 0x01:
                    name = body[8:8 + cch * 2].decode("utf-16-le", "ignore")
                else:
                    name = body[8:8 + cch].decode("latin-1", "ignore")
            except Exception:
                name = f"Sheet{len(sheets) + 1}"
            sheets.append((name.strip() or f"Sheet{len(sheets) + 1}", offset))
        pos = nxt
    offset_map = {off: i for i, (_, off) in enumerate(sheets)}

    # 第二遍：按顺序解析单元格
    cells: Dict[int, Dict[Tuple[int, int], Any]] = {}
    sst: List[str] = []
    cur_sheet: Optional[int] = None
    pos = 0
    pending_sst: Optional[bytes] = None
    sst_segments: List[bytes] = []
    last_cell: Optional[Tuple[int, int, int]] = None   # (sheet, row, col) for FORMULA->STRING

    while pos + 4 <= len(workbook):
        rec, ln = struct.unpack_from("<HH", workbook, pos)
        body = workbook[pos + 4:pos + 4 + ln]
        this_pos = pos
        pos += 4 + ln

        if rec == 0x0809:  # BOF
            if this_pos in offset_map:
                cur_sheet = offset_map[this_pos]
                cells.setdefault(cur_sheet, {})
            continue
        if rec == 0x000A:  # EOF
            continue
        if rec == 0x0085:  # BOUNDSHEET（第二遍忽略）
            continue
        if rec == 0x00FC:  # SST
            sst_segments = [body]
            continue
        if rec == 0x003C:  # CONTINUE
            if sst_segments is not None and sst_segments:
                sst_segments.append(body)
            continue

        if cur_sheet is None:
            continue
        sheet_cells = cells.setdefault(cur_sheet, {})

        if rec == 0x00FD:  # LABELSST（SST 稍后统一解析，先记索引）
            r, c = struct.unpack_from("<HH", body, 0)
            isst = struct.unpack_from("<I", body, 6)[0]
            sheet_cells[(r, c)] = _SstRef(isst)
            last_cell = (cur_sheet, r, c)
        elif rec == 0x0204:  # LABEL
            r, c = struct.unpack_from("<HH", body, 0)
            text, _ = _read_unistr(body, 6)
            sheet_cells[(r, c)] = text
            last_cell = (cur_sheet, r, c)
        elif rec == 0x0203:  # NUMBER
            r, c = struct.unpack_from("<HH", body, 0)
            val = struct.unpack_from("<d", body, 6)[0]
            sheet_cells[(r, c)] = val
            last_cell = (cur_sheet, r, c)
        elif rec == 0x027E:  # RK
            r, c = struct.unpack_from("<HH", body, 0)
            rk = struct.unpack_from("<I", body, 6)[0]
            sheet_cells[(r, c)] = _unpack_rk(rk)
            last_cell = (cur_sheet, r, c)
        elif rec == 0x00BD:  # MULRK
            r, c1 = struct.unpack_from("<HH", body, 0)
            count = (len(body) - 6) // 6
            for k in range(count):
                rk = struct.unpack_from("<I", body, 4 + k * 6 + 2)[0]
                sheet_cells[(r, c1 + k)] = _unpack_rk(rk)
            last_cell = (cur_sheet, r, c1 + max(count - 1, 0))
        elif rec == 0x0006:  # FORMULA
            r, c = struct.unpack_from("<HH", body, 0)
            res = body[6:14]
            if res[6:8] == b"\xFF\xFF":
                kind = res[0]
                if kind == 0:      # 字符串，值在随后的 STRING 记录里
                    last_cell = (cur_sheet, r, c)
                    sheet_cells[(r, c)] = ""
                elif kind == 1:
                    sheet_cells[(r, c)] = bool(res[2])
                elif kind == 2:
                    sheet_cells[(r, c)] = ""
                else:
                    sheet_cells[(r, c)] = ""
            else:
                sheet_cells[(r, c)] = struct.unpack("<d", res)[0]
                last_cell = (cur_sheet, r, c)
        elif rec == 0x0207:  # STRING（公式的字符串结果）
            if last_cell is not None:
                text, _ = _read_unistr(body, 0)
                cells.setdefault(last_cell[0], {})[(last_cell[1], last_cell[2])] = text
        elif rec in (0x0201, 0x00BE):  # BLANK / MULBLANK
            continue
        # 其余记录忽略

    # 解析 SST（放在最后，因为 CONTINUE 已收集齐）
    if sst_segments:
        try:
            reader = _SSTReader(sst_segments)
            total = struct.unpack("<I", reader.read(4))[0]
            unique = struct.unpack("<I", reader.read(4))[0]
            for _ in range(unique):
                sst.append(reader.read_string())
        except Exception:
            sst = sst if isinstance(sst, list) else []

    out: Dict[str, List[List[Any]]] = {}
    for idx, (name, _off) in enumerate(sheets):
        sheet = cells.get(idx, {})
        if not sheet:
            out[name] = []
            continue
        max_row = max(r for r, _ in sheet)
        max_col = max(c for _, c in sheet)
        grid = [[None] * (max_col + 1) for _ in range(max_row + 1)]
        for (r, c), v in sheet.items():
            if isinstance(v, _SstRef):
                v = sst[v.idx] if v.idx < len(sst) else ""
            grid[r][c] = v
        out[name] = grid
    return out


def read_xls(path: str) -> Dict[str, List[List[Any]]]:
    """读取 .xls 文件，返回 {工作表名: 二维列表}。"""
    with open(path, "rb") as fh:
        data = fh.read()
    streams = _read_cfb_streams(data)
    workbook = streams.get("Workbook") or streams.get("Book")
    if not workbook:
        raise XlsError("文件里找不到 Workbook 数据流（可能不是 Excel 97-2003 文件）")
    return _parse_biff(workbook)

