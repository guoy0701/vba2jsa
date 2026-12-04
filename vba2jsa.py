#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""vba2jsa —— 单位换了国产系统（麒麟/统信 + WPS），Excel 宏全挂了？先体检，再转 JSA 草稿。

三个子命令：
  extract  从 .xlsm/.xlsb/.xls/.docm/.doc/.pptm 里取出 VBA 源码（也接受 .bas/.cls/.frm）
  audit    逐模块体检：国产 Linux WPS 上一定跑不了 / 需要改写 / 可以机械转换，给行号和替代办法
  convert  把能机械转换的部分转成 WPS JS 宏（JSA）草稿，转不了的原样保留并加 // TODO:

只用 Python 标准库；OLE 复合文档读取和 MS-OVBA 解压都是本文件自己实现的。
不保证语义等价，转出来的代码必须在 WPS 里实测。MIT License.
"""

from __future__ import annotations

import argparse
import io
import json
import math
import os
import re
import struct
import sys
import zipfile

__version__ = "0.1.0"


class VbaError(Exception):
    """读取/解析出错（文件损坏、不是宏文件等）。"""


# ===========================================================================
# 1. OLE 复合文档（MS-CFB）读取
# ===========================================================================

CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
FREESECT = 0xFFFFFFFF
ENDOFCHAIN = 0xFFFFFFFE
NOSTREAM = 0xFFFFFFFF


class CfbEntry:
    __slots__ = ("sid", "name", "type", "left", "right", "child", "start", "size", "path", "children")

    def __init__(self, sid, name, etype, left, right, child, start, size):
        self.sid, self.name, self.type = sid, name, etype
        self.left, self.right, self.child = left, right, child
        self.start, self.size = start, size
        self.path = ""
        self.children = []


class CfbReader:
    """读 OLE 复合文档（.xls/.doc/vbaProject.bin），只读不写。"""

    def __init__(self, data: bytes):
        if len(data) < 512 or data[:8] != CFB_MAGIC:
            raise VbaError("不是 OLE 复合文档（文件头不对）")
        self.data = data
        major = struct.unpack_from("<H", data, 0x1A)[0]
        self.sector_size = 1 << struct.unpack_from("<H", data, 0x1E)[0]
        self.mini_size = 1 << struct.unpack_from("<H", data, 0x20)[0]
        if self.sector_size not in (512, 4096) or major not in (3, 4):
            raise VbaError("OLE 版本或扇区大小不支持")
        (n_fat, first_dir, _tx, self.mini_cutoff, first_minifat, n_minifat,
         first_difat, n_difat) = struct.unpack_from("<IIIIIIII", data, 0x2C)
        difat = list(struct.unpack_from("<109I", data, 0x4C))
        # DIFAT 链（超大文件才有）
        sect, guard = first_difat, 0
        per = self.sector_size // 4 - 1
        while sect not in (ENDOFCHAIN, FREESECT) and guard < n_difat + 1:
            vals = struct.unpack_from("<%dI" % (per + 1), self._sector(sect))
            difat.extend(vals[:per])
            sect = vals[per]
            guard += 1
        fat_sectors = [s for s in difat if s not in (FREESECT, ENDOFCHAIN)][:n_fat]
        fat = []
        for s in fat_sectors:
            fat.extend(struct.unpack_from("<%dI" % (self.sector_size // 4), self._sector(s)))
        self.fat = fat
        # 目录
        dir_bytes = self._read_chain(first_dir, None)
        self.entries = []
        for i in range(len(dir_bytes) // 128):
            raw = dir_bytes[i * 128:(i + 1) * 128]
            nlen = struct.unpack_from("<H", raw, 64)[0]
            etype = raw[66]
            name = raw[:max(0, nlen - 2)].decode("utf-16-le", "replace") if 2 <= nlen <= 64 else ""
            left, right, child = struct.unpack_from("<III", raw, 68)
            start = struct.unpack_from("<I", raw, 116)[0]
            size = struct.unpack_from("<Q", raw, 120)[0]
            if major == 3:
                size &= 0xFFFFFFFF
            self.entries.append(CfbEntry(i, name, etype, left, right, child, start, size))
        if not self.entries or self.entries[0].type != 5:
            raise VbaError("OLE 目录损坏（没有根目录）")
        root = self.entries[0]
        # 小流（mini stream）
        self.minifat = []
        if n_minifat and first_minifat not in (ENDOFCHAIN, FREESECT):
            mf = self._read_chain(first_minifat, None)
            self.minifat = list(struct.unpack_from("<%dI" % (len(mf) // 4), mf))
        self.ministream = self._read_chain(root.start, root.size) if root.start not in (ENDOFCHAIN, FREESECT) else b""
        # 建路径
        root.path = ""
        self._walk(root, {0})

    def _sector(self, sid: int) -> bytes:
        off = (sid + 1) * self.sector_size
        if off + self.sector_size > len(self.data):
            # 文件尾部扇区可能被截短，补零
            chunk = self.data[off:off + self.sector_size]
            if not chunk:
                raise VbaError("OLE 扇区越界（文件不完整？）")
            return chunk + b"\0" * (self.sector_size - len(chunk))
        return self.data[off:off + self.sector_size]

    def _read_chain(self, start: int, size) -> bytes:
        out, sect, seen = [], start, set()
        while sect not in (ENDOFCHAIN, FREESECT):
            if sect in seen or sect >= len(self.fat):
                raise VbaError("OLE 扇区链损坏")
            seen.add(sect)
            out.append(self._sector(sect))
            sect = self.fat[sect]
            if size is not None and len(out) * self.sector_size >= size:
                break
        b = b"".join(out)
        return b if size is None else b[:size]

    def _read_mini(self, start: int, size: int) -> bytes:
        out, sect, seen = [], start, set()
        while sect not in (ENDOFCHAIN, FREESECT) and len(out) * self.mini_size < size:
            if sect in seen or sect >= len(self.minifat):
                raise VbaError("OLE 小流链损坏")
            seen.add(sect)
            off = sect * self.mini_size
            out.append(self.ministream[off:off + self.mini_size])
            sect = self.minifat[sect]
        return b"".join(out)[:size]

    def _walk(self, storage: CfbEntry, seen: set):
        """seen 记录已经挂到树上的目录项，防止损坏文件里的环。"""
        stack, kids = [storage.child], []
        while stack:
            sid = stack.pop()
            if sid == NOSTREAM or sid >= len(self.entries) or sid in seen:
                continue
            seen.add(sid)
            e = self.entries[sid]
            kids.append(e)
            stack.extend((e.left, e.right))
        for e in kids:
            e.path = (storage.path + "/" + e.name) if storage.path else e.name
            storage.children.append(e)
            if e.type in (1, 5):
                self._walk(e, seen)

    def find(self, path: str):
        low = path.lower()
        for e in self.entries:
            if e.path.lower() == low:
                return e
        return None

    def streams(self):
        return [e for e in self.entries if e.type == 2 and e.path]

    def read(self, entry) -> bytes:
        if isinstance(entry, str):
            e = self.find(entry)
            if e is None:
                raise VbaError("OLE 里找不到流：%s" % entry)
            entry = e
        if entry.size < self.mini_cutoff:
            return self._read_mini(entry.start, entry.size)
        return self._read_chain(entry.start, entry.size)


# ===========================================================================
# 2. MS-OVBA 压缩容器解压（以及测试/造样例用的压缩）
# ===========================================================================

def _copy_token_bits(decompressed_in_chunk: int):
    bit_count = max(math.ceil(math.log2(decompressed_in_chunk)) if decompressed_in_chunk > 1 else 0, 4)
    length_mask = 0xFFFF >> bit_count
    return bit_count, length_mask


def ovba_decompress(data: bytes) -> bytes:
    """MS-OVBA 2.4.1 CompressedContainer 解压。"""
    if not data or data[0] != 0x01:
        raise VbaError("VBA 压缩容器签名不对")
    out = bytearray()
    pos = 1
    n = len(data)
    while pos + 2 <= n:
        header = struct.unpack_from("<H", data, pos)[0]
        chunk_size = (header & 0x0FFF) + 3
        compressed = header & 0x8000
        chunk_end = min(pos + chunk_size, n)
        pos += 2
        chunk_start_out = len(out)
        if not compressed:
            out += data[pos:pos + 4096]
            pos += 4096
            continue
        while pos < chunk_end:
            flags = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= chunk_end:
                    break
                if not (flags >> bit) & 1:
                    out.append(data[pos])
                    pos += 1
                else:
                    if pos + 2 > chunk_end:
                        raise VbaError("VBA 压缩数据截断")
                    token = struct.unpack_from("<H", data, pos)[0]
                    pos += 2
                    bit_count, mask = _copy_token_bits(len(out) - chunk_start_out)
                    length = (token & mask) + 3
                    offset = (token >> (16 - bit_count)) + 1
                    src = len(out) - offset
                    if src < chunk_start_out:
                        raise VbaError("VBA 压缩数据损坏（回指越界）")
                    for k in range(length):  # 可能重叠，逐字节拷
                        out.append(out[src + k])
        pos = chunk_end
    return bytes(out)


def ovba_compress(data: bytes) -> bytes:
    """MS-OVBA 压缩（贪心匹配）。主要给测试和造样例文件用。"""
    out = bytearray(b"\x01")
    for cstart in range(0, len(data), 4096):
        chunk = data[cstart:cstart + 4096]
        body = bytearray()
        i = 0
        heads = {}
        while i < len(chunk):
            flag_pos = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if i >= len(chunk):
                    break
                bit_count, mask = _copy_token_bits(i)
                max_len = mask + 3
                max_off = 1 << bit_count
                best_len, best_off = 0, 0
                for j in reversed(heads.get(chunk[i:i + 3], [])[-64:]):
                    if i - j > max_off:
                        break
                    L = 0
                    while L < max_len and i + L < len(chunk) and chunk[j + L] == chunk[i + L]:
                        L += 1
                    if L > best_len:
                        best_len, best_off = L, i - j
                        if L == max_len:
                            break
                step = best_len if best_len >= 3 else 1
                if best_len >= 3:
                    token = ((best_off - 1) << (16 - bit_count)) | (best_len - 3)
                    body += struct.pack("<H", token)
                    flags |= 1 << bit
                else:
                    body.append(chunk[i])
                for k in range(i, i + step):
                    heads.setdefault(chunk[k:k + 3], []).append(k)
                i += step
            body[flag_pos] = flags
        if len(body) > 4096 or (len(chunk) == 4096 and len(body) >= 4096):
            # 压不小就存原文（必须正好 4096 字节）
            raw = chunk + b"\0" * (4096 - len(chunk))
            out += struct.pack("<H", 0x3000 | 0x0FFF) + raw
        else:
            out += struct.pack("<H", 0x8000 | 0x3000 | (len(body) + 2 - 3)) + body
    return bytes(out)


# ===========================================================================
# 3. 从文件里取 VBA 模块
# ===========================================================================

class Module:
    """一个 VBA 模块。kind: standard / class / document / form"""

    def __init__(self, name: str, kind: str, code: str, source: str = ""):
        self.name = name
        self.kind = kind
        self.code = code.replace("\r\n", "\n").replace("\r", "\n")
        self.source = source

    @property
    def ext(self) -> str:
        return {"standard": ".bas", "form": ".frm"}.get(self.kind, ".cls")

    def to_dict(self):
        return {"name": self.name, "kind": self.kind, "source": self.source, "lines": len(self.code.split("\n"))}


KIND_CN = {"standard": "标准模块", "class": "类模块", "document": "工作表/工作簿模块", "form": "窗体（UserForm）"}


def _codepage_name(cp: int) -> str:
    return {936: "gbk", 950: "big5", 932: "cp932", 949: "cp949", 65001: "utf-8", 1200: "utf-16-le",
            10000: "mac_roman", 10008: "gb2312"}.get(cp, "cp%d" % cp)


def _decode(b: bytes, cp: int) -> str:
    try:
        return b.decode(_codepage_name(cp), "replace")
    except LookupError:
        return b.decode("latin-1")


def parse_dir_stream(dir_bytes: bytes):
    """解析解压后的 VBA/dir 流，返回 (codepage, [ {name, stream, offset, type} ])"""
    pos, n = 0, len(dir_bytes)
    cp = 1252
    mods, cur = [], None
    while pos + 6 <= n:
        rid, size = struct.unpack_from("<HI", dir_bytes, pos)
        pos += 6
        if rid == 0x0009:  # PROJECTVERSION：size 字段固定是 4，后面实际有 6 字节
            pos += 6
            continue
        if pos + size > n:
            break
        data = dir_bytes[pos:pos + size]
        pos += size
        if rid == 0x0003 and size == 2:
            cp = struct.unpack("<H", data)[0]
        elif rid == 0x0019:  # MODULENAME
            cur = {"name": _decode(data, cp), "stream": None, "offset": 0, "type": "standard"}
            mods.append(cur)
        elif cur is not None and rid == 0x0047:  # MODULENAMEUNICODE
            cur["name"] = data.decode("utf-16-le", "replace") or cur["name"]
        elif cur is not None and rid == 0x001A:  # MODULESTREAMNAME
            cur["stream"] = _decode(data, cp)
        elif cur is not None and rid == 0x0032:  # MODULESTREAMNAME unicode
            u = data.decode("utf-16-le", "replace")
            if u:
                cur["stream"] = u
        elif cur is not None and rid == 0x0031 and size == 4:
            cur["offset"] = struct.unpack("<I", data)[0]
        elif cur is not None and rid == 0x0022:
            cur["type"] = "class"
        elif cur is not None and rid == 0x0021:
            cur["type"] = "standard"
        elif rid == 0x0010:
            break
    return cp, mods


def _project_kinds(project_text: str) -> dict:
    """PROJECT 流里 Document=/BaseClass=/Class=/Module= 区分模块种类。"""
    kinds = {}
    for line in project_text.splitlines():
        m = re.match(r"\s*(Document|BaseClass|Class|Module)\s*=\s*([^/\r\n]+)", line)
        if m:
            k = {"Document": "document", "BaseClass": "form", "Class": "class", "Module": "standard"}[m.group(1)]
            kinds[m.group(2).strip().lower()] = k
    return kinds


def extract_from_cfb(cfb: CfbReader, source: str = "") -> list:
    mods = []
    for e in cfb.streams():
        parts = e.path.split("/")
        if parts[-1].lower() != "dir" or len(parts) < 2 or parts[-2].lower() != "vba":
            continue
        vba_dir = "/".join(parts[:-1])
        proj_root = "/".join(parts[:-2])
        cp, infos = parse_dir_stream(ovba_decompress(cfb.read(e)))
        kinds = {}
        pe = cfb.find((proj_root + "/PROJECT") if proj_root else "PROJECT")
        if pe is not None:
            kinds = _project_kinds(_decode(cfb.read(pe), cp))
        for info in infos:
            sname = info["stream"] or info["name"]
            se = cfb.find(vba_dir + "/" + sname)
            if se is None:
                continue
            raw = cfb.read(se)
            try:
                code = _decode(ovba_decompress(raw[info["offset"]:]), cp)
            except VbaError as ex:
                code = "' [vba2jsa] 模块源码解压失败：%s\n" % ex
            kind = kinds.get(info["name"].lower(), info["type"])
            mods.append(Module(info["name"], kind, code, source))
    return mods


def _read_text(path: str) -> str:
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def module_from_text(path: str, text: str = None) -> Module:
    if text is None:
        text = _read_text(path)
    base = os.path.splitext(os.path.basename(path))[0]
    ext = os.path.splitext(path)[1].lower()
    m = re.search(r'^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"', text, re.M | re.I)
    name = m.group(1) if m else base
    kind = {".bas": "standard", ".cls": "class", ".frm": "form"}.get(ext, "standard")
    if ext == ".cls" and re.search(r"^\s*Attribute\s+VB_PredeclaredId\s*=\s*True", text, re.M | re.I) \
            and re.search(r"^\s*Attribute\s+VB_Base\s*=\s*\"0\{00020820|0\{00020819", text, re.M | re.I):
        kind = "document"
    return Module(name, kind, text, path)


def extract(path: str) -> list:
    """从一个文件取出全部 VBA 模块。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".bas", ".cls", ".frm", ".vba", ".txt"):
        return [module_from_text(path)]
    with open(path, "rb") as f:
        data = f.read()
    if data[:8] == CFB_MAGIC:
        mods = extract_from_cfb(CfbReader(data), path)
        if not mods:
            raise VbaError("文件里没有 VBA 工程（没有宏）")
        return mods
    if data[:2] == b"PK":
        try:
            zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile:
            raise VbaError("压缩包损坏")
        mods = []
        for zi in zf.infolist():
            if zi.filename.lower().endswith("vbaproject.bin"):
                mods.extend(extract_from_cfb(CfbReader(zf.read(zi)), path + "!" + zi.filename))
        if not mods:
            raise VbaError("文件里没有 vbaProject.bin（这个文件没有宏，或是 .xlsx/.docx）")
        return mods
    raise VbaError("不认识的文件格式：%s" % os.path.basename(path))


def collect_modules(paths) -> list:
    """接受文件或目录（目录里找宏文件和 .bas/.cls/.frm）。"""
    exts = (".xlsm", ".xlsb", ".xls", ".xla", ".xlam", ".docm", ".doc", ".dotm", ".pptm", ".bas", ".cls", ".frm")
    mods = []
    for p in paths:
        if os.path.isdir(p):
            for root, _dirs, files in os.walk(p):
                for f in sorted(files):
                    if f.lower().endswith(exts) and not f.startswith("~$"):
                        fp = os.path.join(root, f)
                        try:
                            mods.extend(extract(fp))
                        except VbaError as e:
                            # 扫目录时一个文件没宏/损坏不该让整批停下（共享盘里大多数 .xls/.doc 本来就没宏）
                            sys.stderr.write("跳过 %s：%s\n" % (fp, e))
        else:
            mods.extend(extract(p))
    return mods


# ===========================================================================
# 4. 词法：逻辑行、注释、记号
# ===========================================================================

class Tok:
    __slots__ = ("kind", "val", "sp", "low", "suffix")

    def __init__(self, kind, val, sp=False, suffix=""):
        self.kind = kind      # num str date id op brk
        self.val = val
        self.sp = sp          # 前面有没有空格
        self.low = val.lower() if isinstance(val, str) else val
        self.suffix = suffix

    def __repr__(self):
        return "%s:%r" % (self.kind, self.val)


_DATE_RE = re.compile(r"#(\d{1,4}[/-]\d{1,2}[/-]\d{1,4}(\s+\d{1,2}:\d{2}(:\d{2})?(\s*[AaPp][Mm])?)?|\d{1,2}:\d{2}(:\d{2})?(\s*[AaPp][Mm])?)#")
_NUM_RE = re.compile(r"&[Hh][0-9A-Fa-f]+&?|&[Oo][0-7]+&?|(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?[%&!#@^]?")


def _is_id_start(c):
    return c.isalpha() or c == "_" or ord(c) > 127


def _is_id_char(c):
    return c.isalnum() or c == "_" or ord(c) > 127


def split_comment(line: str):
    """把一行分成 (代码, 注释)；注释不含开头的 ' 或 Rem。"""
    i, n, in_str = 0, len(line), False
    while i < n:
        c = line[i]
        if c == '"':
            in_str = not in_str
        elif not in_str:
            if c == "'":
                return line[:i], line[i + 1:]
            if c in "Rr" and line[i:i + 3].lower() == "rem" and (i + 3 == n or line[i + 3] in " \t:") \
                    and (line[:i].strip() == "" or line[:i].rstrip().endswith(":")):
                return line[:i], line[i + 3:].lstrip(" ")
        i += 1
    return line, None


def tokenize(code: str) -> list:
    toks, i, n = [], 0, len(code)
    while i < n:
        c = code[i]
        if c in " \t":
            i += 1
            continue
        sp = i > 0 and code[i - 1] in " \t"
        if c == '"':
            j, buf = i + 1, []
            while j < n:
                if code[j] == '"':
                    if j + 1 < n and code[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(code[j])
                j += 1
            toks.append(Tok("str", "".join(buf), sp))
            i = j + 1
            continue
        if c == "#":
            m = _DATE_RE.match(code, i)
            prev = toks[-1] if toks else None
            if m and (prev is None or prev.kind == "op" and prev.val not in (")",)):
                toks.append(Tok("date", m.group(1), sp))
                i = m.end()
                continue
        if c == "[":
            j = code.find("]", i)
            if j > i:
                toks.append(Tok("brk", code[i + 1:j], sp))
                i = j + 1
                continue
        if c.isdigit() or (c == "." and i + 1 < n and code[i + 1].isdigit() and (not toks or toks[-1].kind == "op" and toks[-1].val != ")")) \
                or (c == "&" and i + 1 < n and code[i + 1] in "HhOo" and _NUM_RE.match(code, i)):
            m = _NUM_RE.match(code, i)
            if m and m.end() > i:
                toks.append(Tok("num", m.group(0), sp))
                i = m.end()
                continue
        if _is_id_start(c):
            j = i + 1
            while j < n and _is_id_char(code[j]):
                j += 1
            name, suffix = code[i:j], ""
            if j < n and code[j] in "$%&!#@" and (j + 1 >= n or not _is_id_char(code[j + 1])):
                if not (code[j] == "!" and j + 1 < n and _is_id_start(code[j + 1])):
                    suffix = code[j]
                    j += 1
            toks.append(Tok("id", name, sp, suffix))
            i = j
            continue
        two = code[i:i + 2]
        if two in ("<>", "<=", ">=", ":=", "=<", "=>"):
            toks.append(Tok("op", {"=<": "<=", "=>": ">="}.get(two, two), sp))
            i += 2
            continue
        toks.append(Tok("op", c, sp))
        i += 1
    return toks


class Stmt:
    """一条语句。lineno 是它在模块里的物理行号（续行取第一行）。"""
    __slots__ = ("lineno", "code", "toks", "comment", "label", "first", "last")

    def __init__(self, lineno, code, toks, comment=None, label=None):
        self.lineno, self.code, self.toks, self.comment, self.label = lineno, code, toks, comment, label
        self.first = self.last = True


def _strip_designer(lines):
    """导出的 .frm 开头有 VERSION/Begin…End 设计器块，跳过到第一行 Attribute。"""
    if lines and lines[0].strip().upper().startswith("VERSION"):
        for k, l in enumerate(lines):
            if l.lstrip().lower().startswith("attribute "):
                return k
    return 0


def logical_lines(code: str):
    """[(行号, 代码, 注释)]：处理 ' _' 续行，去掉 Attribute 行和窗体设计器块。"""
    lines = code.split("\n")
    out = []
    start = _strip_designer(lines)
    i = start
    while i < len(lines):
        lineno = i + 1
        code_part, comment = split_comment(lines[i])
        while comment is None and re.search(r"(^|\s)_\s*$", code_part) and i + 1 < len(lines):
            i += 1
            nxt_code, comment = split_comment(lines[i])
            code_part = re.sub(r"(^|\s)_\s*$", " ", code_part) + nxt_code.strip()
        i += 1
        if re.match(r"\s*Attribute\s+VB_", code_part, re.I):
            continue
        out.append((lineno, code_part.rstrip(), comment))
    return out


def _single_line_if(toks):
    if not toks or toks[0].low != "if":
        return False
    for k, t in enumerate(toks):
        if t.kind == "id" and t.low == "then":
            return k + 1 < len(toks)
    return False


def statements(code: str) -> list:
    """把模块拆成语句列表（冒号分隔的拆开；单行 If 不拆）。"""
    res = []
    for lineno, code_part, comment in logical_lines(code):
        toks = tokenize(code_part)
        label = None
        if len(toks) >= 2 and toks[0].kind == "id" and toks[1].kind == "op" and toks[1].val == ":" \
                and toks[0].low not in ("else",):
            label, toks = toks[0].val, toks[2:]
        elif toks and toks[0].kind == "num" and re.fullmatch(r"\d+", toks[0].val):
            label, toks = toks[0].val, toks[1:]
            if toks and toks[0].kind == "op" and toks[0].val == ":":
                toks = toks[1:]
        groups = []
        if _single_line_if(toks):
            groups = [toks]
        else:
            cur = []
            for t in toks:
                if t.kind == "op" and t.val == ":" and not _single_line_if(cur):
                    if cur:
                        groups.append(cur)
                    cur = []
                else:
                    cur.append(t)
            if cur:
                groups.append(cur)
        if not groups:
            res.append(Stmt(lineno, code_part.strip(), [], comment, label))
            continue
        made = []
        for g in groups:
            made.append(Stmt(lineno, code_part.strip(), g, None, None))
        made[0].label = label
        made[-1].comment = comment
        for k, s in enumerate(made):
            s.first, s.last = k == 0, k == len(made) - 1
        res.extend(made)
    return res


def mask_strings(code: str) -> str:
    return re.sub(r'"(?:[^"]|"")*"', '""', code)


# ===========================================================================
# 5. 体检（audit）
# ===========================================================================

BLOCKER, REWRITE, MECH = "blocker", "rewrite", "mechanical"
TIER_CN = {BLOCKER: "国产 Linux WPS 上一定跑不了", REWRITE: "需要改写", MECH: "可以机械转换"}

_USERFORM_ADVICE = ("VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的"
                    "“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。")

# CreateObject/GetObject 的 ProgID → (档位, 说明, 替代办法)
PROGIDS = [
    (r"scripting\.filesystemobject", BLOCKER, "FileSystemObject 文件/文件夹操作",
     "Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。"),
    (r"scripting\.dictionary", REWRITE, "Scripting.Dictionary 字典",
     "改用 JS 自带的 Map：d.Exists(k)→d.has(k)，d(k)=v→d.set(k, v)，d(k)→d.get(k)，d.Keys→[...d.keys()]，d.Count→d.size。"),
    (r"vbscript\.regexp", REWRITE, "VBScript.RegExp 正则",
     "改用 JS 自带的 RegExp：re.Pattern/Global/IgnoreCase→new RegExp(pattern, \"gi\")，re.Test(s)→re.test(s)，re.Replace(s, r)→s.replace(re, r)，re.Execute(s)→s.matchAll(re)。"),
    (r"adodb\.", BLOCKER, "ADODB 连数据库",
     "国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。"),
    (r"dao\.|access\.application", BLOCKER, "Access/DAO 数据库",
     "同 ADODB：先导出成表格再处理，或改由服务器端脚本处理。"),
    (r"outlook\.", BLOCKER, "Outlook 发邮件",
     "国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。"),
    (r"wscript\.shell|wscript\.network|shell\.application|wshshell", BLOCKER, "WScript/Shell 系统对象",
     "运行外部程序、读写注册表、弹系统窗口这些在 Linux 版 JSA 里都做不了。能去掉就去掉；读用户名用 Application.UserName。"),
    (r"msxml2\.|microsoft\.xmlhttp|winhttp\.|serverxmlhttp", BLOCKER, "XMLHTTP/WinHttp 联网请求",
     "COM 联网对象在 Linux 版 JSA 里不能用。改成在浏览器/业务系统里导出数据再导入表格；确需联网要在 WPS 里实测有没有可用的接口。"),
    (r"internetexplorer\.|shdocvw\.", BLOCKER, "控制 IE 浏览器",
     "国产系统没有 IE。网页抓取改为手工导出，或另写独立脚本（不在 WPS 里）。"),
    (r"word\.application|word\.document|excel\.application|powerpoint\.application|wps\.application|et\.application|ket\.application|kwps\.application", BLOCKER, "跨程序 COM 调用（Word/Excel/PPT）",
     "Linux 版 JSA 不支持 CreateObject 启动别的程序。Excel 内部的事直接用当前程序对象；要生成 Word 文档的，改成先在表格里生成内容再用 WPS 文字的邮件合并。"),
    (r"scripting\.", BLOCKER, "Scripting 运行库对象",
     "Linux 版 JSA 不支持 CreateObject。按用途改写：字典用 Map，文件操作改成工作表里列路径。"),
]

CTRL_EVENT_RE = re.compile(r"^(CommandButton|ComboBox|ListBox|CheckBox|TextBox|OptionButton|ToggleButton|SpinButton|ScrollBar|Image|Label|Frame|MultiPage|TabStrip)\d+_\w+$", re.I)
DOC_EVENT_RE = re.compile(r"^(Workbook|Worksheet|Chart|App)_\w+$", re.I)
API_HINTS = {
    "sleep": "Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。",
    "gettickcount": "计时改用 Date.now()（毫秒）。",
    "getusername": "取用户名改用 Application.UserName。",
    "getcomputername": "取机器名没有对应，删掉或让用户在单元格里填。",
    "shellexecute": "打开文件/网址做不了，改为在单元格里放超链接让用户点。",
    "findwindow": "找窗口句柄、操作别的窗口在国产系统上做不了，删掉这部分。",
    "messagebox": "改用 MsgBox(...)。",
    "urldownloadtofile": "下载文件做不了，改为手工下载后导入。",
    "openclipboard": "剪贴板 API 做不了，改用单元格中转数据。",
}

# (档位, 规则号, 正则(在去掉字符串内容的代码上匹配；None 表示另行判断), 标题, 替代办法)
FUNC_RULES = [
    (BLOCKER, "shell", r"(?<![\w.])Shell\s*(\(|\s+[\"\w])", "Shell 运行外部程序",
     "Linux 版 JSA 不支持 Shell。运行外部程序/批处理的步骤要挪到 WPS 外面手工做，或另写独立脚本。"),
    (BLOCKER, "dir", r"(?<![\w.])Dir\$?\b(?!\s*=[^=])", "Dir 遍历文件夹/判断文件存在",
     "Linux 版 JSA 不支持 Dir。做法：让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先把多个文件手工合并成一个工作簿再处理。"),
    (BLOCKER, "fileio", r"(^|:)\s*(Open\s+.+\s+For\s+(Input|Output|Append|Binary|Random)\b|Line\s+Input\s*#|Print\s*#|Write\s*#|Input\s*#|Get\s*#|Put\s*#|Close\b|Lock\s*#|Unlock\s*#|Seek\s*#|Reset\s*$)",
     "Open/Print #/Line Input 文本文件读写",
     "Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。"),
    (BLOCKER, "fileio", r"(?<![\w.])(FreeFile|EOF|LOF)\b", "FreeFile/EOF/LOF 文件句柄", "同上：文件读写要改成导入/另存工作表。"),
    (BLOCKER, "fs", r"(^|:)\s*(Kill|FileCopy|MkDir|RmDir|ChDir|ChDrive|SetAttr)\b|(^|:)\s*Name\s+.+\s+As\s+|(?<![\w.])(FileLen|FileDateTime|GetAttr|CurDir)\$?\b",
     "Kill/FileCopy/MkDir 等文件系统操作", "Linux 版 JSA 没有这些文件系统语句。删除、复制、建目录的步骤改为手工做，宏只处理表格内容。"),
    (BLOCKER, "ontime", r"\.OnTime\b", "Application.OnTime 定时运行",
     "定时任务在国产 Linux 版 WPS 上不可用。改为人工点按钮运行，或由系统任务计划定时打开文件（需另行配置，不在宏里）。"),
    (BLOCKER, "sendkeys", r"(?<![\w])SendKeys\b", "SendKeys 模拟按键", "模拟按键做不了也不可靠。直接调用对应的对象方法（如 .Copy/.PasteSpecial/.Calculate）代替。"),
    (BLOCKER, "registry", r"(?<![\w.])(GetSetting|SaveSetting|DeleteSetting|GetAllSettings)\b", "GetSetting/SaveSetting 读写注册表",
     "Linux 没有注册表。设置项改存到一个隐藏工作表的单元格里。"),
    (BLOCKER, "environ", r"(?<![\w.])Environ\$?\s*\(", "Environ 读环境变量", "Linux 版 JSA 没有 Environ。用户名用 Application.UserName；路径改为让用户在单元格里填。"),
    (BLOCKER, "activex", r"\bOLEObjects\b|\bMSForms\.|\bDataObject\b|\bPutInClipboard\b|\bGetFromClipboard\b|\bControls\.Add\b",
     "ActiveX 控件 / MSForms 对象", "国产 Linux 版 WPS 不支持 ActiveX 控件。工作表上的按钮改成“形状”并指定宏；下拉框改用数据有效性；剪贴板改用单元格中转。"),
    (BLOCKER, "vbe", r"\bVBProject\b|\bVBComponents\b|\bCodeModule\b", "操作 VBA 工程本身（VBProject）", "JSA 没有 VBE 对象模型，删掉这部分。"),
    (BLOCKER, "xl4", r"\bExecuteExcel4Macro\b", "ExecuteExcel4Macro 旧宏表函数", "改用对应的对象模型属性；读关闭的工作簿改为先打开再读。"),
    (BLOCKER, "appactivate", r"(?<![\w.])AppActivate\b", "AppActivate 切换窗口", "国产系统上做不了，删掉。"),
    (BLOCKER, "userform", r"(^|:)\s*(Load|Unload)\s+\w+|\bUserForms\b", "加载/卸载窗体（Load/Unload）", _USERFORM_ADVICE),
    (REWRITE, "winpath", None, "Windows 路径",
     "国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\\ 和 \\\\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。"),
    (REWRITE, "condcomp", r"^\s*#(If|ElseIf|Else|End\s*If|Const)\b", "条件编译 #If", "JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。"),
    (REWRITE, "dialog", r"\b(FileDialog|GetOpenFilename|GetSaveAsFilename|Dialogs)\b", "文件选择对话框",
     "国产 Linux 版 WPS 上是否可用要实测；最稳的是让用户把路径填在单元格里。"),
    (REWRITE, "wait", r"\.Wait\b|(?<![\w.])Sleep\b", "Application.Wait / Sleep 等待", "JSA 宏是一次跑完的，等待逻辑要删掉或拆成多次运行。"),
    (REWRITE, "doevents", r"(?<![\w.])DoEvents\b", "DoEvents", "JSA 不需要也不支持，转换时已去掉；长循环如果卡界面，改成分批处理。"),
    (REWRITE, "onerror", r"(^|:)\s*On\s+Error\b|(^|:)\s*Resume\b", "On Error 错误处理",
     "JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。"),
    (REWRITE, "err", r"(?<![\w.])Err\.(Number|Description|Raise|Clear|Source)\b", "Err 对象", "改成 catch (e) 里的 e.message；Err.Raise 改成 throw new Error(\"…\")。"),
    (REWRITE, "goto", r"(^|:)\s*(GoTo|GoSub)\b|(^|:)\s*Return\s*$|\bThen\s+GoTo\b", "GoTo/GoSub 跳转", "JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。"),
    (REWRITE, "with", r"(^|:)\s*With\b", "With 块", "JS 没有 With。转换时已展开成临时变量（__w1 之类），请复核里面每个以点开头的成员是否都对上了。"),
    (REWRITE, "collection", r"\bNew\s+Collection\b|\bAs\s+Collection\b|\bAs\s+(New\s+)?(Scripting\.)?Dictionary\b",
     "Collection/Dictionary 集合", "JS 用数组或 Map：c.Add x→arr.push(x)，c.Count→arr.length，c(i)→arr[i-1]（Collection 从 1 开始）；字典见 Scripting.Dictionary 那条。"),
    (REWRITE, "regexp", r"\bAs\s+(New\s+)?(VBScript_RegExp_55\.)?RegExp\b", "RegExp 正则对象", "改用 JS 自带的 RegExp。"),
    (REWRITE, "like", r"\bLike\b", "Like 模糊匹配", "转换时用 vbx.Like 近似实现（* ? # [ ]），请复核模式串。"),
    (REWRITE, "format", r"(?<![\w.])Format\$?\s*\(", "Format 格式化", "转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。"),
    (REWRITE, "date", r"(?<![\w.])(Now|Date|Time|DateAdd|DateDiff|DateSerial|DateValue|TimeSerial|Year|Month|Day|Weekday|Hour|Minute|Second|CDate|IsDate)\$?\b(?!\s*=[^=])",
     "日期函数", "JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。"),
    (REWRITE, "named", r":=", "命名参数（:=）", "JS 不支持按名字传参。按 JSA 文档里的参数顺序改成位置参数，中间不要的参数写 undefined。"),
    (REWRITE, "bang", r"\w!\w", "! 写法（rs!字段、Sheets!名称）", "改成 .Item(\"名称\") 或 .Fields(\"字段\") 的写法。"),
    (REWRITE, "typeblock", r"(^|:)\s*((Public|Private)\s+)?Type\s+\w+\s*$", "自定义类型 Type", "JS 用普通对象 {a: 0, b: \"\"} 代替。"),
    (REWRITE, "classmod", r"(^|:)\s*((Public|Private|Friend)\s+)?Property\s+(Get|Let|Set)\b|\bClass_(Initialize|Terminate)\b|(^|:)\s*Implements\b|\bRaiseEvent\b|\bWithEvents\b|(^|:)\s*((Public|Private)\s+)?Event\s+\w+",
     "类模块写法（Property/事件）", "改写成 JS 的 class（get/set 属性），事件改成回调函数。"),
    (REWRITE, "static", r"(^|:)\s*Static\s+\w+(\s|\(|$)", "Static 静态局部变量", "JS 没有静态局部变量，挪到函数外面作为模块级变量。"),
    (REWRITE, "optcompare", r"^\s*Option\s+Compare\s+Text\b", "Option Compare Text 不区分大小写比较", "JS 字符串比较区分大小写，比较前统一 .toUpperCase()。"),
    (REWRITE, "optbase", r"^\s*Option\s+Base\s+1\b", "Option Base 1", "转换时数组下标保留原值，Array() 仍从 0 开始，请复核。"),
    (REWRITE, "evaluate", r"(?<![\w.])Evaluate\s*\(|\.Evaluate\s*\(|\bApplication\.Run\b|\bCallByName\b", "Evaluate / Application.Run / CallByName",
     "JSA 里这些写法是否可用要实测；Run 调别的工作簿里的宏在国产系统上基本不可用，改成把代码合进来。"),
    (REWRITE, "beep", r"(^|:)\s*Beep\s*$", "Beep", "JSA 没有，转换时已去掉。"),
    (REWRITE, "events", None, "工作簿/工作表事件过程", "JSA 也有事件，但写法不同（要在 WPS 里重新挂接），国产 Linux 版是否支持要实测。"),
]
_RULE = {r[1]: r for r in FUNC_RULES}

EARLY_BIND_RE = re.compile(r"\bAs\s+(New\s+)?(Scripting\.FileSystemObject|FileSystemObject|Scripting\.(File|Folder|TextStream)|TextStream|ADODB\.\w+|DAO\.\w+|Outlook\.\w+|MSXML2\.\w+|WshShell|IWshRuntimeLibrary\.\w+|Word\.\w+|PowerPoint\.\w+|SHDocVw\.\w+|InternetExplorer|WinHttp\.\w+|MSForms\.\w+)\b", re.I)
DECLARE_RE = re.compile(r"^\s*((Public|Private|Global)\s+)?Declare\s+(PtrSafe\s+)?(Function|Sub)\s+(\w+)\s+Lib\s+\"([^\"]*)\"", re.I)
PROC_RE = re.compile(r"^\s*((Public|Private|Friend|Static)\s+)*(Sub|Function|Property\s+(Get|Let|Set))\s+([^\s(]+)", re.I)
DIM_RE = re.compile(r"^\s*(Dim|Private|Public|Global|Static|ReDim(\s+Preserve)?)\s+(?!Sub\b|Function\b|Property\b|Declare\b|Const\b|Type\b|Enum\b|Event\b)(.*)$", re.I)
END_PROC_RE = re.compile(r"^\s*End\s+(Sub|Function|Property)\b", re.I)


class Finding:
    __slots__ = ("module", "line", "tier", "rule", "title", "code", "advice")

    def __init__(self, module, line, tier, rule, title, code, advice):
        self.module, self.line, self.tier, self.rule = module, line, tier, rule
        self.title, self.code, self.advice = title, code.strip(), advice

    def to_dict(self):
        return {k: getattr(self, k) for k in self.__slots__}


def _top_split(toks, sep=","):
    parts, cur, depth = [], [], 0
    for t in toks:
        if t.kind == "op" and t.val == "(":
            depth += 1
        elif t.kind == "op" and t.val == ")":
            depth -= 1
        if depth == 0 and ((t.kind == "op" and t.val == sep) or (t.kind == "id" and t.low == sep)):
            parts.append(cur)
            cur = []
        else:
            cur.append(t)
    parts.append(cur)
    return parts


def _match_paren(toks, i):
    """toks[i] 是 '('，返回配对的 ')' 下标。"""
    d = 0
    for j in range(i, len(toks)):
        if toks[j].kind == "op" and toks[j].val == "(":
            d += 1
        elif toks[j].kind == "op" and toks[j].val == ")":
            d -= 1
            if d == 0:
                return j
    return len(toks) - 1


_ADDR_RE = re.compile(r"\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?")


def _value_default_hits(toks):
    """顶层出现 Range(...)/Cells(...) 后面不跟 .属性，说明在用省略的默认属性 Value。"""
    if not toks or toks[0].low in ("set", "for", "with", "call", "dim", "private", "public", "static"):
        return False
    if toks[0].low not in ("if", "elseif", "do", "loop", "while", "select", "case", "let"):
        j = chain_end(toks)
        if not (j < len(toks) and toks[j].kind == "op" and toks[j].val == "="):
            return False   # 语句调用（如 .Copy dst.Cells(r, 1)）的参数多半是要对象，不算省略 .Value
    i, n, depth = 0, len(toks), 0
    while i < n:
        t = toks[i]
        if t.kind == "op" and t.val == "(":
            depth += 1
        elif t.kind == "op" and t.val == ")":
            depth -= 1
        elif depth == 0 and t.kind == "id" and t.low in ("range", "cells") and i + 1 < n and toks[i + 1].val == "(":
            j = _match_paren(toks, i + 1)
            nxt = toks[j + 1] if j + 1 < n else None
            if (nxt is None or not (nxt.kind == "op" and nxt.val in (".", "("))) and not (i == 0 and nxt is None):
                return True
            i = j
        elif depth == 0 and t.kind == "brk" and _ADDR_RE.fullmatch(t.val):
            nxt = toks[i + 1] if i + 1 < n else None
            if nxt is None or not (nxt.kind == "op" and nxt.val == "."):
                return True
        i += 1
    return False


def audit_module(mod: Module, form_names=()) -> dict:
    """体检一个模块，返回 {module, kind, lines, code_lines, findings[], mechanical{}}"""
    findings, mech = [], {}
    form_low = {f.lower() for f in form_names}
    lls = logical_lines(mod.code)
    tainted, api_names, byref = {}, {}, {}
    code_lines = 0

    def add(line, tier, rule, title, code, advice):
        for f in findings:
            if f.line == line and f.rule == rule and f.title == title:
                return
        findings.append(Finding(mod.name, line, tier, rule, title, code, advice))

    def mech_add(key, line):
        mech.setdefault(key, []).append(line)

    if mod.kind == "form":
        add(1, BLOCKER, "userform", "整个模块是 VBA 窗体（UserForm）", "（窗体模块 %s）" % mod.name,
            _USERFORM_ADVICE + "下面列出的窗体代码仍可参考。")

    # 第一遍：收集 API 名和“外部对象”变量
    for _ln, code, _c in lls:
        m = DECLARE_RE.match(code)
        if m:
            api_names[m.group(5).lower()] = (m.group(5), m.group(6))
        for mm in re.finditer(r"\b(?:Set\s+)?(\w+)\s*=\s*(?:CreateObject|GetObject)\s*\(\s*\"([^\"]*)\"", code, re.I):
            for pat, tier, title, adv in PROGIDS:
                if re.match(pat, mm.group(2), re.I):
                    if tier == BLOCKER:
                        tainted[mm.group(1).lower()] = (title, adv)
                    break
        for mm in re.finditer(r"\b(\w+)\s+As\s+(New\s+)?([\w.]+)", code, re.I):
            if EARLY_BIND_RE.search("As " + (mm.group(2) or "") + mm.group(3)):
                tainted[mm.group(1).lower()] = ("外部库对象 " + mm.group(3), "这个对象来自 Windows 的 COM 库，国产 Linux 版 WPS 没有，按用途改写。")
        for mm in re.finditer(r"\bSet\s+(\w+)\s*=\s*(\w+)\.\w+", code, re.I):
            if mm.group(2).lower() in tainted:
                tainted[mm.group(1).lower()] = tainted[mm.group(2).lower()]

    for lineno, code, comment in lls:
        if not code.strip():
            if comment is not None:
                mech_add("注释", lineno)
            continue
        code_lines += 1
        masked = mask_strings(code)
        toks = tokenize(code)

        pm = PROC_RE.match(masked)
        if pm:
            pname = pm.group(5)
            mech_add("Sub/Function → function", lineno)
            if CTRL_EVENT_RE.match(pname) and mod.kind in ("document", "form"):
                add(lineno, BLOCKER, "activex", "ActiveX 控件事件 %s" % pname, code,
                    "国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。")
            elif DOC_EVENT_RE.match(pname) and mod.kind in ("document", "class"):
                add(lineno, REWRITE, "events", _RULE["events"][3] + "（%s）" % pname, code, _RULE["events"][4])
            params = re.search(r"\((.*)\)", masked)
            if params and params.group(1).strip():
                for p in params.group(1).split(","):
                    pw = p.split()
                    if not pw or "byval" in [w.lower() for w in pw]:
                        continue
                    names = [w for w in pw if w.lower() not in ("optional", "byref", "paramarray")]
                    if names:
                        byref.setdefault(lineno, []).append(re.sub(r"\(.*", "", names[0]))

        m = DECLARE_RE.match(code)
        if m:
            fname, lib = m.group(5), m.group(6)
            add(lineno, BLOCKER, "api", "调用 Windows API：%s（%s）" % (fname, lib), code,
                API_HINTS.get(fname.lower(), "Windows API 在国产 Linux 上不存在。弄清这个 API 是干什么用的，换成 WPS 对象模型里的办法，或者删掉这一功能。"))
            continue
        for t in toks:
            if t.kind == "id" and t.low in api_names:
                add(lineno, BLOCKER, "api", "调用 Windows API：%s" % api_names[t.low][0], code,
                    API_HINTS.get(t.low, "Windows API 在国产 Linux 上不存在，换做法或删掉。"))
                break
        for mm in re.finditer(r"\b(CreateObject|GetObject)\s*\(\s*(\"([^\"]*)\")?", code, re.I):
            progid, hit = mm.group(3), None
            if progid is not None:
                for pat, tier, title, adv in PROGIDS:
                    if re.match(pat, progid, re.I):
                        hit = (tier, title, adv)
                        break
            if hit is None:
                hit = (BLOCKER, "CreateObject(%s)" % (progid if progid is not None else "变量"),
                       "Linux 版 JSA 不支持 CreateObject。弄清这个对象用来做什么，换成 WPS 对象模型或 JS 自带功能。")
            tier, title, adv = hit
            if tier == REWRITE:
                add(lineno, REWRITE, "collection" if "Dictionary" in title else "regexp", title, code, adv)
                add(lineno, REWRITE, "createobject", "CreateObject 本身（国产 Linux 版 JSA 不支持，但有现成替代）", code,
                    "convert 会自动换成 vbx 里的 JS 实现（用法和原来一样）；手改的话：" + adv)
            else:
                add(lineno, BLOCKER, "createobject", title, code, adv)
        mm = EARLY_BIND_RE.search(masked)
        if mm:
            add(lineno, BLOCKER, "earlybind", "引用外部库类型 %s" % mm.group(2), code,
                "这个类型来自 Windows 的 COM 库（工具→引用），国产 Linux 版 WPS 没有。按用途改写。")
        if tainted and not re.search(r"\b(CreateObject|GetObject)\b", code, re.I) \
                and not re.match(r"^\s*(Dim|Private|Public|Static)\b", code, re.I):
            for t in toks:
                if t.kind == "id" and t.low in tainted:
                    title, adv = tainted[t.low]
                    add(lineno, BLOCKER, "createobject", "用到外部对象 %s（%s）" % (t.val, title), code, adv)
                    break
        for mm in re.finditer(r"\b(\w+)\.(Show|Hide)\b", masked):
            nm = mm.group(1)
            if nm.lower() in form_low or re.match(r"(UserForm\d*|frm\w*)$", nm, re.I) or (nm.lower() == "me" and mod.kind == "form"):
                add(lineno, BLOCKER, "userform", "显示/隐藏窗体 %s.%s" % (nm, mm.group(2)), code, _USERFORM_ADVICE)
        for mm in re.finditer(r"\bAs\s+(New\s+)?(\w+)", masked):
            if mm.group(2).lower() in form_low:
                add(lineno, BLOCKER, "userform", "使用窗体 %s" % mm.group(2), code, _USERFORM_ADVICE)
        for tier, rid, pat, title, adv in FUNC_RULES:
            if pat is None or not re.search(pat, masked, re.I):
                continue
            if rid in ("dir", "date") and re.match(r"^\s*(Dim|Private|Public|Const|Static)\b", masked, re.I):
                continue
            if rid == "wait" and "sleep" in api_names:
                continue
            add(lineno, tier, rid, title, code, adv)
        if re.search(r"\"([A-Za-z]:\\|\\\\)", code) or re.search(r"&\s*\"\\|\"\\\"\s*&", code):
            add(lineno, REWRITE, "winpath", _RULE["winpath"][3], code, _RULE["winpath"][4])
        # 数组、Variant
        dm = DIM_RE.match(masked)
        if dm:
            untyped, arrays = [], []
            for part in _top_split(tokenize(dm.group(3))):
                if part and part[0].low == "withevents":
                    part = part[1:]
                if not part or part[0].kind != "id":
                    continue
                name = part[0].val
                if len(part) > 1 and part[1].val == "(":
                    arrays.append(name)
                if not any(t.low == "as" for t in part) and not part[0].suffix:
                    untyped.append(name)
                elif any(t.low == "variant" for t in part):
                    untyped.append(name)
            if dm.group(1).lower().startswith("redim"):
                add(lineno, REWRITE, "array", "ReDim 动态数组", code,
                    "转换时用 vbx.redim 保留原下标；ReDim Preserve 的行为（只能改最后一维）请复核。")
            elif arrays:
                add(lineno, REWRITE, "array", "数组下标（%s）" % "、".join(arrays), code,
                    "JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。")
            if untyped and not dm.group(1).lower().startswith("redim"):
                add(lineno, REWRITE, "variant", "没写类型或 Variant：%s" % "、".join(untyped), code,
                    "JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。")
            mech_add("Dim → let", lineno)
        if re.search(r"(?<![\w.])(LBound|UBound)\s*\(", masked, re.I):
            add(lineno, REWRITE, "array", "LBound/UBound 数组边界", code, "转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。")
        if re.match(r"^\s*\w+\s*=\s*.*\b(Range|Resize|CurrentRegion|UsedRange)\b.*\.Value2?\s*$", masked, re.I) and \
                (re.search(r"\"[^\"]*:[^\"]*\"", code) or re.search(r"Resize|CurrentRegion|UsedRange|Range\s*\([^()]*,", code, re.I)):
            add(lineno, REWRITE, "array", "把一片单元格读进数组", code,
                "VBA 读出的是从 1 开始的二维数组，JSA 是从 0 开始的 JS 数组。转换时用 vbx.from2D 补成从 1 开始，原下标照用；写回时用 vbx.to2D，请在 WPS 里实测返回结构。")
        if _value_default_hits(toks):
            add(lineno, REWRITE, "valuedefault", "省略了 .Value（默认属性）", code,
                "JSA 没有默认属性，必须写 .Value2（读写都行）。转换时能看出来的地方已自动补上，请复核。")
        # 机械项计数
        if re.search(r"(?<![\w&])&(?![HhOo][0-9A-Fa-f])", masked):
            mech_add("& 拼接 → +", lineno)
        if re.match(r"^\s*(If|ElseIf)\b", masked, re.I):
            mech_add("If/ElseIf → if", lineno)
        if re.match(r"^\s*Select\s+Case\b", masked, re.I):
            mech_add("Select Case → if/else if", lineno)
        if re.match(r"^\s*For\s+Each\b", masked, re.I):
            mech_add("For Each → for", lineno)
        elif re.match(r"^\s*For\b", masked, re.I):
            mech_add("For → for", lineno)
        if re.match(r"^\s*(Do|Loop|While|Wend)\b", masked, re.I):
            mech_add("Do/While 循环 → while", lineno)
        if re.match(r"^\s*((Public|Private)\s+)?Const\b", masked, re.I):
            mech_add("Const → const", lineno)
        if re.search(r"\.Value\b", masked, re.I):
            mech_add(".Value → .Value()/.Value2", lineno)
        if re.search(r"(?<![\w])(Cells|Worksheets|Sheets|Workbooks)\s*\(", masked, re.I):
            mech_add("Cells(i,j)/Sheets(x) → .Item(...)", lineno)
        if re.search(r"(?<![\w.])(Len|Left|Right|Mid|InStr|Trim|UCase|LCase|Replace|Split|Join|CStr|CDbl|CLng|CInt|Val|Round|Abs|Sqr|Int|Fix|IsNumeric|IsEmpty|IIf|Chr|Asc)\$?\s*\(", masked, re.I):
            mech_add("VBA 内置函数 → vbx 兼容函数", lineno)
        if re.search(r"\bvb(Yes|No|OK|Cancel|YesNo|OKOnly|OKCancel|YesNoCancel|Information|Question|Exclamation|Critical)\b", masked, re.I):
            mech_add("MsgBox 常量 vbXxx → jsXxx", lineno)
        if "^" in masked:
            mech_add("^ 乘方 → Math.pow", lineno)
        if comment is not None:
            mech_add("注释", lineno)

    # ByRef：参数在过程里被赋值
    if byref:
        all_lines = [(ln, mask_strings(c)) for ln, c, _ in lls]
        for start, names in byref.items():
            body = []
            for ln, c in all_lines:
                if ln <= start:
                    continue
                if END_PROC_RE.match(c):
                    break
                body.append((ln, c))
            for nm in names:
                for ln, c in body:
                    if re.match(r"^\s*(Set\s+|Let\s+)?%s\s*=" % re.escape(nm), c, re.I):
                        add(ln, REWRITE, "byref", "改了传进来的参数 %s（VBA 默认按引用传）" % nm, c,
                            "VBA 里参数默认按引用传，改了会影响调用方；JS 里数字/文字参数改了不会传回去。需要传回的，改成 return 返回值或传一个对象。")
                        break
    findings.sort(key=lambda f: (f.line, f.tier != BLOCKER))
    return {"module": mod.name, "kind": mod.kind, "source": mod.source, "lines": len(mod.code.split("\n")),
            "code_lines": code_lines, "findings": findings, "mechanical": mech}


def verdict(blockers: int, rewrites: int) -> str:
    if blockers:
        return "红：有 %d 处在国产 Linux 版 WPS 上一定跑不了，不换做法就不能用" % blockers
    if rewrites:
        return "黄：没有硬伤，转换后还要人工改 %d 处" % rewrites
    return "绿：基本可以机械转换，转完在 WPS 里实测即可"


def audit(mods: list) -> dict:
    forms = [m.name for m in mods if m.kind == "form"]
    res = [audit_module(m, forms) for m in mods]
    tb = sum(1 for r in res for f in r["findings"] if f.tier == BLOCKER)
    tr = sum(1 for r in res for f in r["findings"] if f.tier == REWRITE)
    return {"tool": "vba2jsa", "version": __version__, "modules": res, "blockers": tb, "rewrites": tr,
            "verdict": verdict(tb, tr)}


def _md_cell(s: str, limit=80) -> str:
    s = s.replace("|", "\\|").replace("\n", " ")
    return s if len(s) <= limit else s[:limit - 1] + "…"


def _lines_brief(lines, k=6):
    s = "、".join(str(x) for x in lines[:k])
    return s + ("…" if len(lines) > k else "")


def render_markdown(rep: dict, title="VBA 宏体检报告（目标：国产 Linux 版 WPS JS 宏）") -> str:
    out = ["# " + title, ""]
    out.append("> 由 vba2jsa %s 生成。只读体检，不改原文件。“一定跑不了”的依据：国产 Linux 版 WPS 没有 VBA，只有 JS 宏，"
               "且不支持 Shell、Dir、Open、CreateObject 和 ActiveX/COM。结论供迁移排工作量用，最终以 WPS 里实测为准。" % rep["version"])
    out.append("")
    out.append("**总评：%s**" % rep["verdict"])
    out.append("")
    out.append("| 模块 | 类型 | 代码行 | 一定跑不了 | 需要改写 | 可机械转换(行) | 结论 |")
    out.append("|---|---|---:|---:|---:|---:|---|")
    for r in rep["modules"]:
        b = sum(1 for f in r["findings"] if f.tier == BLOCKER)
        w = sum(1 for f in r["findings"] if f.tier == REWRITE)
        mlines = len({ln for v in r["mechanical"].values() for ln in v})
        out.append("| %s | %s | %d | %d | %d | %d | %s |" % (r["module"], KIND_CN.get(r["kind"], r["kind"]), r["code_lines"],
                                                       b, w, mlines, verdict(b, w).split("：")[0]))
    out.append("")
    for tier in (BLOCKER, REWRITE):
        items = [f for r in rep["modules"] for f in r["findings"] if f.tier == tier]
        out.append("## %s（%d 处）" % (TIER_CN[tier], len(items)))
        out.append("")
        if not items:
            out.append("没有。")
            out.append("")
            continue
        out.append("| 模块 | 行 | 问题 | 原代码 | 替代办法 |")
        out.append("|---|---:|---|---|---|")
        for f in items:
            out.append("| %s | %d | %s | `%s` | %s |" % (f.module, f.line, _md_cell(f.title, 40),
                                                     _md_cell(f.code, 60).replace("`", "'"), _md_cell(f.advice, 170)))
        out.append("")
    out.append("## %s（convert 会自动处理）" % TIER_CN[MECH])
    out.append("")
    any_m = False
    for r in rep["modules"]:
        if not r["mechanical"]:
            continue
        any_m = True
        items = sorted(r["mechanical"].items(), key=lambda kv: -len(kv[1]))
        out.append("- **%s**：" % r["module"] + "；".join("%s %d 处（行 %s）" % (k, len(v), _lines_brief(v)) for k, v in items))
    if not any_m:
        out.append("没有。")
    out.append("")
    out.append("## 下一步")
    out.append("")
    out.append("1. 先处理“一定跑不了”的：这些不是改语法能解决的，要换做法（替代办法列在表里）。")
    out.append("2. 运行 `python vba2jsa.py convert <文件> -o 输出目录` 生成 JS 宏草稿，搜索 `TODO:` 逐条处理。")
    out.append("3. 草稿贴进 WPS 的 JS 宏编辑器，用一份复制出来的数据逐个函数实测，和原 Excel 的结果对一遍。")
    out.append("")
    return "\n".join(out)


def render_json(rep: dict) -> str:
    d = dict(rep)
    d["modules"] = [dict(r, findings=[f.to_dict() for f in r["findings"]]) for r in rep["modules"]]
    return json.dumps(d, ensure_ascii=False, indent=2)


# ===========================================================================
# 6. 转换（convert）：VBA → WPS JS 宏（JSA）草稿
# ===========================================================================

class ConvertError(Exception):
    """这一句转换器看不懂，要原样保留并标 TODO。"""


class N:
    """表达式语法树节点。"""
    __slots__ = ("t", "a", "b", "c")

    def __init__(self, t, a=None, b=None, c=None):
        self.t, self.a, self.b, self.c = t, a, b, c

    def __repr__(self):
        return "N(%s,%r,%r,%r)" % (self.t, self.a, self.b, self.c)


# VBA 运算符优先级（数字越大越先算）
BIN_PREC = {"imp": 1, "eqv": 2, "xor": 3, "or": 4, "and": 5,
            "=": 7, "<>": 7, "<": 7, ">": 7, "<=": 7, ">=": 7, "like": 7, "is": 7,
            "&": 8, "+": 9, "-": 9, "mod": 10, "\\": 11, "*": 12, "/": 12, "^": 14}
# JS 输出时的优先级
P_TERN, P_OR, P_AND, P_EQ, P_REL, P_ADD, P_MUL, P_UN, P_CALL, P_ATOM = 3, 4, 5, 9, 10, 12, 13, 15, 19, 20

JS_RESERVED = {"break", "case", "catch", "class", "const", "continue", "debugger", "default", "delete", "do", "else",
               "enum", "export", "extends", "false", "finally", "for", "function", "if", "import", "in", "instanceof",
               "new", "null", "return", "super", "switch", "this", "throw", "true", "try", "typeof", "var", "void",
               "while", "with", "yield", "let", "static", "implements", "interface", "package", "private",
               "protected", "public", "await", "arguments", "eval", "undefined", "NaN", "Infinity", "vbx"}

CONSTS = {"true": "true", "false": "false", "nothing": "null", "empty": "undefined", "null": "null",
          "vbcrlf": '"\\r\\n"', "vbnewline": '"\\r\\n"', "vbcr": '"\\r"', "vblf": '"\\n"', "vbtab": '"\\t"',
          "vbnullstring": '""', "vbnullchar": '"\\0"', "vbback": '"\\b"', "vbformfeed": '"\\f"',
          "vbverticaltab": '"\\v"',
          "vbblack": "0", "vbred": "255", "vbgreen": "65280", "vbyellow": "65535", "vbblue": "16711680",
          "vbmagenta": "16711935", "vbcyan": "16776960", "vbwhite": "16777215",
          "vbbinarycompare": "0", "vbtextcompare": "1", "vbusesystemdayofweek": "0",
          "vbsunday": "1", "vbmonday": "2", "vbtuesday": "3", "vbwednesday": "4", "vbthursday": "5",
          "vbfriday": "6", "vbsaturday": "7", "vbnormalfocus": "1", "vbhide": "0"}
for _c in ("OKOnly", "OKCancel", "AbortRetryIgnore", "YesNoCancel", "YesNo", "RetryCancel", "Critical", "Question",
           "Exclamation", "Information", "DefaultButton1", "DefaultButton2", "DefaultButton3", "OK", "Cancel",
           "Abort", "Retry", "Ignore", "Yes", "No"):
    CONSTS["vb" + _c.lower()] = "js" + _c          # WPS JSA 的 MsgBox 常量是 jsYesNo 这种写法（需实测）

NOARG_BUILTINS = {"now": "new Date()", "date": "vbx.Date()", "time": "vbx.Time()", "timer": "vbx.Timer()",
                  "rnd": "Math.random()"}
NATIVE = {"sqr": "Math.sqrt", "abs": "Math.abs", "int": "Math.floor", "fix": "Math.trunc", "exp": "Math.exp",
          "log": "Math.log", "sin": "Math.sin", "cos": "Math.cos", "tan": "Math.tan", "atn": "Math.atan",
          "sgn": "Math.sign", "cdbl": "Number", "csng": "Number", "ccur": "Number", "cdec": "Number",
          "chr": "String.fromCharCode", "chrw": "String.fromCharCode", "isarray": "Array.isArray",
          "msgbox": "MsgBox", "inputbox": "InputBox"}
VBX_FUNCS = {n.lower(): n for n in (
    "Len", "Left", "Right", "Mid", "InStr", "InStrRev", "Trim", "LTrim", "RTrim", "UCase", "LCase", "Replace",
    "Split", "Join", "StrComp", "StrReverse", "Space", "String", "Asc", "AscW", "Hex", "Oct", "CStr", "CLng",
    "CInt", "CByte", "CBool", "CDate", "CVar", "Val", "Round", "IsNumeric", "IsEmpty", "IsNull", "IsObject",
    "IsDate", "Format", "Year", "Month", "Day", "Hour", "Minute", "Second", "Weekday", "DateSerial", "DateAdd",
    "DateDiff", "DateValue", "TimeSerial", "TimeValue", "MonthName", "TypeName", "UBound", "LBound", "Filter",
    "Nz")}
STR_FUNCS = {"left", "right", "mid", "trim", "ltrim", "rtrim", "ucase", "lcase", "replace", "format", "cstr", "chr",
             "chrw", "space", "string", "join", "strreverse", "hex", "oct", "monthname", "typename"}
# 不带括号时要补 () 的常用方法
NOARG_METHODS = {"add", "open", "copy", "paste", "select", "activate", "delete", "clear", "clearcontents",
                 "clearformats", "save", "saveas", "close", "calculate", "autofit", "insert", "pastespecial",
                 "protect", "unprotect", "merge", "unmerge", "printout", "printpreview", "refresh", "show", "hide",
                 "removeall", "movenext", "keys", "items", "setfocus", "removeduplicates", "showalldata",
                 "additem", "quit"}
# Cells(1,2)/Sheets("x") 这类集合，JS 里要写 .Item(...)
ITEM_GLOBALS = {"cells", "worksheets", "sheets", "workbooks", "rows", "columns", "charts", "names", "shapes",
                "windows"}
ITEM_MEMBERS = ITEM_GLOBALS | {"areas", "listobjects", "pivottables", "chartobjects", "listrows", "listcolumns",
                               "fields", "controls", "hyperlinks", "comments", "borders"}
RANGE_MEMBERS = {"range", "cells", "offset", "resize"}
MULTI_MEMBERS = {"currentregion", "usedrange", "entirerow", "entirecolumn", "rows", "columns", "resize",
                 "mergearea", "specialcells"}
SET_RANGE_NAMES = RANGE_MEMBERS | MULTI_MEMBERS | {"intersect", "union", "find", "findnext", "end", "activecell",
                                                   "selection", "item"}
SCALAR_TYPES = {"long", "integer", "double", "single", "currency", "byte", "string", "boolean", "date", "longlong",
                "longptr", "decimal"}
NUM_TYPES = {"long", "integer", "double", "single", "currency", "byte", "longlong", "longptr", "decimal"}
# 常用方法的参数顺序（命名参数 → 位置参数用；照 Excel 对象模型，JSA 需实测）
NAMED_SIGS = {
    "add": [["Before", "After", "Count", "Type"]],
    "copy": [["Destination"], ["Before", "After"]],
    "move": [["Before", "After"]],
    "close": [["SaveChanges", "Filename", "RouteWorkbook"]],
    "pastespecial": [["Paste", "Operation", "SkipBlanks", "Transpose"]],
    "find": [["What", "After", "LookIn", "LookAt", "SearchOrder", "SearchDirection", "MatchCase", "MatchByte",
              "SearchFormat"]],
    "saveas": [["Filename", "FileFormat", "Password", "WriteResPassword", "ReadOnlyRecommended", "CreateBackup",
                "AccessMode", "ConflictResolution", "AddToMru", "TextCodepage", "TextVisualLayout", "Local"]],
    "open": [["Filename", "UpdateLinks", "ReadOnly", "Format", "Password", "WriteResPassword",
              "IgnoreReadOnlyRecommended", "Origin", "Delimiter", "Editable", "Notify", "Converter", "AddToMru",
              "Local", "CorruptLoad"]],
    "autofilter": [["Field", "Criteria1", "Operator", "Criteria2", "VisibleDropDown"]],
    "delete": [["Shift"]],
    "insert": [["Shift", "CopyOrigin"]],
    "resize": [["RowSize", "ColumnSize"]],
    "offset": [["RowOffset", "ColumnOffset"]],
    "removeduplicates": [["Columns", "Header"]],
    "msgbox": [["Prompt", "Buttons", "Title", "HelpFile", "Context"]],
    "inputbox": [["Prompt", "Title", "Default", "XPos", "YPos", "HelpFile", "Context"]],
    "sort": [["Key1", "Order1", "Key2", "Type", "Order2", "Key3", "Order3", "Header", "OrderCustom", "MatchCase",
              "Orientation", "SortMethod", "DataOption1", "DataOption2", "DataOption3"]],
    "replace": [["What", "Replacement", "LookAt", "SearchOrder", "MatchCase", "MatchByte", "SearchFormat",
                 "ReplaceFormat"]],
}
# 体检里这些“需要改写”的条目会在转出的代码里写成 TODO（其余的转换器已经处理了）
AUDIT_TODO_RULES = {"onerror", "err", "goto", "bang", "typeblock", "classmod", "static", "optcompare", "evaluate",
                    "events", "byref", "winpath", "dialog", "wait", "condcomp", "like", "date", "optbase"}
ONCE_PER_PROC_RULES = {"date"}
DATE_FUNCS = {"now", "date", "time", "dateserial", "timeserial", "datevalue", "timevalue", "cdate", "dateadd"}
_FMT_DATE_RE = re.compile(r"(yyyy|yy|mmmm|mmm|mm|m|dd|d|hh|h|nn|n|ss|s|[-/:年月日时分秒_ .])+", re.I)
_FMT_NAMED = {"general number", "fixed", "standard", "percent", "short date", "long date", "@"}


def js_ident(name: str) -> str:
    return name + "_" if name in JS_RESERVED else name


def js_str(s: str) -> str:
    return json.dumps(s, ensure_ascii=False)


def _num_js(v: str) -> str:
    low = v.lower()
    if low.startswith("&h"):
        return "0x" + v[2:].rstrip("&").upper()
    if low.startswith("&o"):
        return "0o" + v[2:].rstrip("&")
    if v.startswith("&"):
        return "0o" + v[1:].rstrip("&")
    s = v.rstrip("%&!#@^")
    s = re.sub(r"[dD]", "e", s)
    if s.startswith("."):
        s = "0" + s
    if s.endswith("."):
        s = s[:-1]
    return s


def toks_text(toks) -> str:
    out = []
    for k, t in enumerate(toks):
        if k and t.sp:
            out.append(" ")
        if t.kind == "str":
            out.append('"' + t.val.replace('"', '""') + '"')
        elif t.kind == "date":
            out.append("#" + t.val + "#")
        elif t.kind == "brk":
            out.append("[" + t.val + "]")
        elif t.kind == "id":
            out.append(t.val + t.suffix)
        else:
            out.append(t.val)
    return "".join(out)


def _is_op(t, v) -> bool:
    return t is not None and t.kind == "op" and t.val == v


def _is_kw(t, *words) -> bool:
    return t is not None and t.kind == "id" and t.low in words


def _find_top(toks, word, start=0):
    """顶层（不在括号里、不是 .成员名）第一个关键字的位置。"""
    depth = 0
    for k in range(start, len(toks)):
        t = toks[k]
        if _is_op(t, "("):
            depth += 1
        elif _is_op(t, ")"):
            depth -= 1
        elif depth == 0 and t.kind == "id" and t.low == word and not (k and _is_op(toks[k - 1], ".")):
            return k
    return None


def _split_top(toks, seps):
    parts, cur, depth = [], [], 0
    for t in toks:
        if _is_op(t, "("):
            depth += 1
        elif _is_op(t, ")"):
            depth -= 1
        if depth == 0 and t.kind == "op" and t.val in seps:
            parts.append(cur)
            cur = []
        else:
            cur.append(t)
    parts.append(cur)
    return parts


class ExprParser:
    """VBA 表达式 → 语法树（优先级爬升）。"""

    def __init__(self, toks, with_var=None):
        self.toks, self.i, self.with_var = toks, 0, with_var

    def peek(self, k=0):
        j = self.i + k
        return self.toks[j] if j < len(self.toks) else None

    def next(self):
        t = self.peek()
        if t is None:
            raise ConvertError("表达式不完整")
        self.i += 1
        return t

    def expect(self, v):
        t = self.next()
        if not _is_op(t, v):
            raise ConvertError("这里应该是 %s" % v)

    def done(self):
        return self.i >= len(self.toks)

    def parse_all(self):
        if not self.toks:
            raise ConvertError("缺表达式")
        e = self.expr()
        if not self.done():
            raise ConvertError("看不懂这部分：%s" % toks_text(self.toks[self.i:]))
        return e

    def expr(self, minp=0):
        left = self.unary()
        while True:
            t = self.peek()
            if t is None:
                break
            op = t.val if t.kind == "op" else (t.low if t.kind == "id" else None)
            p = BIN_PREC.get(op)
            if p is None or p < minp:
                break
            self.i += 1
            left = N("bin", op, left, self.expr(p + 1))
        return left

    def unary(self):
        t = self.peek()
        if _is_kw(t, "not"):
            self.i += 1
            return N("un", "not", self.expr(7))
        if _is_op(t, "-") or _is_op(t, "+"):
            self.i += 1
            return N("un", t.val, self.expr(13))
        return self.postfix(self.primary())

    def primary(self):
        t = self.next()
        if t.kind == "num":
            return N("num", _num_js(t.val))
        if t.kind == "str":
            return N("str", t.val)
        if t.kind == "date":
            return N("date", t.val)
        if t.kind == "brk":
            return N("brk", t.val)
        if _is_op(t, "("):
            e = self.expr()
            self.expect(")")
            return N("paren", e)
        if _is_op(t, "."):
            if not self.with_var:
                raise ConvertError("以点开头的成员不在 With 块里")
            nm = self.next()
            if nm.kind != "id":
                raise ConvertError("点后面应该是成员名")
            return N("mem", N("raw", self.with_var), nm.val)
        if t.kind == "id":
            if t.low == "new":
                parts = [self.next().val]
                while _is_op(self.peek(), ".") and self.peek(1) is not None and self.peek(1).kind == "id":
                    self.i += 1
                    parts.append(self.next().val)
                return N("new", ".".join(parts))
            if t.low in ("typeof", "addressof"):
                raise ConvertError("%s 写法 JS 里没有对应" % t.val)
            if t.low in ("then", "to", "step", "else", "in", "and", "or", "mod", "is", "like", "xor"):
                raise ConvertError("这里不该出现 %s" % t.val)
            return N("id", t.val, t.suffix)
        raise ConvertError("看不懂的符号 %s" % t.val)

    def postfix(self, node):
        while True:
            t = self.peek()
            nx = self.peek(1)
            if _is_op(t, ".") and nx is not None and nx.kind == "id":
                self.i += 2
                node = N("mem", node, nx.val)
            elif _is_op(t, "!") and nx is not None and nx.kind in ("id", "brk"):
                self.i += 2
                node = N("bang", node, nx.val)
            elif _is_op(t, "("):
                node = N("call", node, self.args_paren())
            else:
                return node

    def _one_arg(self, out):
        t = self.peek()
        if t is None or _is_op(t, ",") or _is_op(t, ")"):
            out.append((None, None))
            return
        name = None
        if t.kind == "id" and _is_op(self.peek(1), ":="):
            name = t.val
            self.i += 2
        elif _is_kw(t, "byval", "byref"):
            self.i += 1
        out.append((name, self.expr()))

    def args_paren(self):
        self.expect("(")
        out = []
        if _is_op(self.peek(), ")"):
            self.i += 1
            return out
        while True:
            self._one_arg(out)
            t = self.next()
            if _is_op(t, ")"):
                return out
            if not _is_op(t, ","):
                raise ConvertError("参数列表里看不懂：%s" % t.val)

    def args_free(self):
        """不带括号的参数列表（语句调用：MsgBox "a", vbOKOnly）"""
        out = []
        if self.done():
            return out
        while True:
            self._one_arg(out)
            if self.done():
                return out
            t = self.next()
            if not _is_op(t, ","):
                raise ConvertError("参数列表里看不懂：%s" % t.val)


def chain_end(toks, i=0):
    """语句开头的“对象.成员(参数).成员”链在哪里结束。"""
    n = len(toks)
    if i >= n:
        return i
    if _is_op(toks[i], ".") and i + 1 < n and toks[i + 1].kind == "id":
        i += 2
    elif toks[i].kind in ("id", "brk"):
        i += 1
    else:
        return i
    while i < n:
        t = toks[i]
        if (_is_op(t, ".") or _is_op(t, "!")) and i + 1 < n and toks[i + 1].kind in ("id", "brk"):
            i += 2
        elif _is_op(t, "(") and not t.sp:
            i = _match_paren(toks, i) + 1
        else:
            break
    return i


class Var:
    __slots__ = ("name", "kind", "vbtype")

    def __init__(self, name, kind, vbtype=None):
        self.name, self.kind, self.vbtype = name, kind, vbtype


def kind_of(vbtype, is_array=False):
    if is_array:
        return "array"
    t = (vbtype or "").lower()
    if t.endswith("()"):
        return "array"
    if t in ("", "variant"):
        return "variant"
    if t in SCALAR_TYPES:
        return "scalar"
    if t == "collection":
        return "coll"
    if t in ("dictionary", "scripting.dictionary"):
        return "dict"
    if t in ("range", "excel.range"):
        return "range"
    return "object"


def default_init(vbtype):
    t = (vbtype or "").lower()
    if t in NUM_TYPES:
        return "0"
    if t == "string":
        return '""'
    if t == "boolean":
        return "false"
    return None


def parse_proc_header(toks):
    i, n, mods = 0, len(toks), []
    while i < n and _is_kw(toks[i], "public", "private", "friend", "static", "global"):
        mods.append(toks[i].low)
        i += 1
    if i >= n or not _is_kw(toks[i], "sub", "function", "property"):
        return None
    kind = toks[i].low
    i += 1
    acc = None
    if kind == "property":
        if i >= n or not _is_kw(toks[i], "get", "let", "set"):
            return None
        acc = toks[i].low
        i += 1
    if i >= n or toks[i].kind != "id":
        return None
    name = toks[i].val
    i += 1
    params = []
    if i < n and _is_op(toks[i], "("):
        j = _match_paren(toks, i)
        inner = toks[i + 1:j]
        i = j + 1
        if inner:
            for part in _split_top(inner, (",",)):
                params.append(_parse_param(part))
    rettype = None
    if i < n and _is_kw(toks[i], "as"):
        rettype = "".join(t.val for t in toks[i + 1:])
    return {"name": name, "kind": kind, "acc": acc, "params": params, "rettype": rettype, "mods": mods}


def _parse_param(part):
    p = {"optional": False, "byval": False, "paramarray": False, "array": False, "type": None, "default": None}
    k = 0
    while k < len(part) and _is_kw(part[k], "optional", "byval", "byref", "paramarray"):
        if part[k].low != "byref":
            p[part[k].low] = True
        k += 1
    if k >= len(part) or part[k].kind != "id":
        raise ConvertError("参数写法看不懂")
    p["name"] = part[k].val
    k += 1
    if k < len(part) and _is_op(part[k], "("):
        p["array"] = True
        k = _match_paren(part, k) + 1
    if k < len(part) and _is_kw(part[k], "as"):
        k += 1
        st = k
        while k < len(part) and not _is_op(part[k], "="):
            k += 1
        p["type"] = "".join(t.val for t in part[st:k])
    if k < len(part) and _is_op(part[k], "="):
        p["default"] = part[k + 1:]
    return p


def decl_rest(toks):
    """Dim/Static/Public/Private/Global 声明变量 → (关键字, 后面的记号)；不是声明返回 None。"""
    if not toks or toks[0].kind != "id":
        return None
    k = toks[0].low
    nxt = toks[1] if len(toks) > 1 else None
    if k in ("dim", "static"):
        if k == "static" and _is_kw(nxt, "sub", "function", "property"):
            return None
        return k, toks[1:]
    if k in ("public", "private", "global", "friend"):
        if nxt is None or _is_kw(nxt, "sub", "function", "property", "declare", "const", "type", "enum", "event",
                                 "static"):
            return None
        return k, toks[1:]
    return None


def const_rest(toks):
    i = 0
    while i < len(toks) and _is_kw(toks[i], "public", "private", "global"):
        i += 1
    if i < len(toks) and _is_kw(toks[i], "const"):
        return toks[i + 1:]
    return None


def parse_decl_parts(rest):
    parts = []
    for part in _split_top(rest, (",",)):
        if not part:
            continue
        k = 0
        if _is_kw(part[0], "withevents"):
            k = 1
        if k >= len(part) or part[k].kind != "id":
            raise ConvertError("声明写法看不懂")
        name, suffix = part[k].val, part[k].suffix
        k += 1
        bounds = None
        if k < len(part) and _is_op(part[k], "("):
            j = _match_paren(part, k)
            inner = part[k + 1:j]
            k = j + 1
            bounds = []
            if inner:
                for d in _split_top(inner, (",",)):
                    ti = _find_top(d, "to")
                    bounds.append((d[:ti], d[ti + 1:]) if ti is not None else (None, d))
        vtype, is_new = None, False
        if k < len(part) and _is_kw(part[k], "as"):
            k += 1
            if k < len(part) and _is_kw(part[k], "new"):
                is_new = True
                k += 1
            st = k
            while k < len(part) and not _is_op(part[k], "*"):
                k += 1
            vtype = "".join(t.val for t in part[st:k])
        elif suffix:
            vtype = {"$": "String", "%": "Integer", "&": "Long", "!": "Single", "#": "Double",
                     "@": "Currency"}.get(suffix)
        parts.append({"name": name, "bounds": bounds, "type": vtype, "new": is_new})
    return parts


def _contains(node, pred):
    if isinstance(node, N):
        if pred(node):
            return True
        for x in (node.a, node.b, node.c):
            if _contains(x, pred):
                return True
    elif isinstance(node, list):
        for x in node:
            if isinstance(x, tuple):
                if _contains(x[1], pred):
                    return True
            elif _contains(x, pred):
                return True
    return False


class ModuleConverter:
    """把一个 VBA 模块转成 JSA 草稿。"""

    def __init__(self, mod: Module, audit_res: dict, project_procs: dict):
        self.mod = mod
        self.stmts = statements(mod.code)
        self.proc_names = dict(project_procs)
        self.fby = {}
        for f in audit_res["findings"]:
            self.fby.setdefault(f.line, []).append(f)
        self.out = []
        self.stack = []
        self.notes = []
        self.suppress = set()
        self.todo_lines_done = set()
        self.module_vars = {}
        self.cur = None
        self.with_vars = []
        self.counter = 0
        self.catch_mode = False
        self.n_todo = 0
        self.n_throw = 0
        self.stmt_proc = [None] * len(self.stmts)
        self.hoisted = set()
        self.idx = 0
        self.once_done = set()
        self.me_noted = False
        self.user_types = set()
        for st in self.stmts:
            tk = st.toks
            i0 = 1 if tk and _is_kw(tk[0], "public", "private") else 0
            if len(tk) == i0 + 2 and _is_kw(tk[i0], "type") and tk[i0 + 1].kind == "id":
                self.user_types.add(tk[i0 + 1].low)

    # ---------- 作用域 ----------
    def lookup(self, low):
        if self.cur is not None and low in self.cur["vars"]:
            return self.cur["vars"][low]
        return self.module_vars.get(low)

    def is_func_name(self, low):
        c = self.cur
        return c is not None and c["returns"] and low == c["name"].lower()

    def _declare(self, scope, name, kind, vbtype=None):
        low = name.lower()
        if low in scope:
            v = scope[low]
            if v.kind == "variant" and kind != "variant" or v.kind == "object" and kind in ("dict", "coll", "range"):
                v.kind = kind
            return v
        v = Var(name, kind, vbtype)
        scope[low] = v
        return v

    def _infer_rhs(self, rhs, is_set):
        txt = toks_text(rhs).lower().replace(" ", "")
        if re.match(r'(createobject|getobject)\("scripting\.dictionary"\)', txt) or \
                re.match(r"new(scripting\.)?dictionary$", txt):
            return "dict"
        if re.match(r"newcollection$", txt):
            return "coll"
        if is_set:
            try:
                node = ExprParser(rhs, "__w").parse_all()
            except ConvertError:
                return "object"
            last = node
            while last.t == "call":
                last = last.a
            nm = (last.b if last.t == "mem" else last.a if last.t == "id" else "") or ""
            return "range" if isinstance(nm, str) and nm.lower() in SET_RANGE_NAMES else "object"
        if re.match(r"(array|split|vbx)\(", txt):
            return "array"
        try:
            node = ExprParser(rhs, "__w").parse_all()
        except ConvertError:
            return None
        if self.multi_range(node, True):
            return "array"
        return None

    def prepass(self):
        cur = None
        for idx, s in enumerate(self.stmts):
            toks = s.toks
            self.stmt_proc[idx] = cur
            if cur is not None and s.label:
                cur["labels"].add(s.label.lower())
                for s2 in self.stmts[idx:]:
                    if s2.toks:
                        t0 = s2.toks[0]
                        if _is_kw(t0, "next"):
                            cur["label_next"][s.label.lower()] = "next"
                        elif _is_kw(t0, "end") and len(s2.toks) > 1 and _is_kw(s2.toks[1], "sub", "function", "property"):
                            cur["label_next"][s.label.lower()] = "end"
                        break
            if not toks:
                continue
            hdr = parse_proc_header(toks)
            if hdr:
                returns = hdr["kind"] == "function" or (hdr["kind"] == "property" and hdr["acc"] == "get")
                cur = {"name": hdr["name"], "hdr": hdr, "returns": returns, "vars": {}, "hoist": [],
                       "implicit": [], "labels": set(), "try_used": False, "label_next": {}}
                for p in hdr["params"]:
                    self._declare(cur["vars"], p["name"], kind_of(p["type"], p["array"] or p["paramarray"]),
                                  p["type"])
                self.stmt_proc[idx] = cur
                self.cur = cur
                continue
            if _is_kw(toks[0], "end") and len(toks) > 1 and _is_kw(toks[1], "sub", "function", "property"):
                cur = None
                self.cur = None
                continue
            scope = cur["vars"] if cur is not None else self.module_vars
            dr = decl_rest(toks)
            cr = const_rest(toks)
            if dr or cr is not None:
                if cur is not None:
                    cur["hoist"].append(idx)
                    self.hoisted.add(idx)
                try:
                    if dr:
                        for d in parse_decl_parts(dr[1]):
                            k = kind_of(d["type"], d["bounds"] is not None)
                            if d["new"] and k == "object":
                                k = "object"
                            self._declare(scope, d["name"], k, d["type"])
                    else:
                        for part in _split_top(cr, (",",)):
                            if part and part[0].kind == "id":
                                self._declare(scope, part[0].val, "scalar")
                except ConvertError:
                    pass
                continue
            if cur is None:
                continue
            # 赋值、For、ReDim：找没声明的变量，顺便推断类型
            k0 = toks[0].low if toks[0].kind == "id" else None
            if k0 == "redim":
                rest = toks[1:]
                if _is_kw(rest[0] if rest else None, "preserve"):
                    rest = rest[1:]
                for part in _split_top(rest, (",",)):
                    if part and part[0].kind == "id":
                        self._implicit(cur, part[0].val, "array")
                continue
            if k0 == "for":
                if len(toks) > 2 and _is_kw(toks[1], "each") and toks[2].kind == "id":
                    self._implicit(cur, toks[2].val, "variant")
                elif len(toks) > 1 and toks[1].kind == "id":
                    self._implicit(cur, toks[1].val, "scalar")
                continue
            is_set = k0 in ("set", "let")
            body = toks[1:] if is_set else toks
            if not body or body[0].kind != "id" or k0 in ("if", "elseif", "do", "loop", "while", "select", "case",
                                                         "with", "call", "on", "exit", "goto", "resume"):
                continue
            j = chain_end(body)
            if j == 1 and j < len(body) and _is_op(body[j], "="):
                name = body[0].val
                low = name.lower()
                kind = self._infer_rhs(body[2:], is_set)
                if self.lookup(low) is not None:
                    if kind:
                        v = self.lookup(low)
                        if v.kind == "variant" or (v.kind == "object" and kind in ("dict", "coll", "range")):
                            v.kind = kind
                elif low != cur["name"].lower() and low not in CONSTS and low not in self.proc_names \
                        and low not in ("me", "activecell", "selection", "application"):
                    self._implicit(cur, name, kind or ("object" if is_set else "variant"))
        self.cur = None

    def _implicit(self, cur, name, kind):
        low = name.lower()
        if low in cur["vars"]:
            v = cur["vars"][low]
            if v.kind == "variant" and kind != "variant":
                v.kind = kind
            return
        if low in self.module_vars or low == cur["name"].lower() or low in CONSTS:
            return
        cur["vars"][low] = Var(name, kind)
        cur["implicit"].append(name)

    # ---------- 输出 ----------
    def line(self, lvl, text):
        self.out.append(("    " * max(lvl, 0) + text) if text else "")

    def todo_lines(self, s):
        if s.lineno in self.todo_lines_done:
            return []
        self.todo_lines_done.add(s.lineno)
        res = []
        for f in self.fby.get(s.lineno, []):
            if f.rule in self.suppress:
                continue
            if f.rule == "userform" and f.line == 1 and self.mod.kind == "form" and f.title.startswith("整个模块"):
                continue
            if f.tier == BLOCKER:
                res.append("// TODO: [跑不了] 第%d行 %s —— %s" % (f.line, f.title, f.advice))
            elif f.rule in AUDIT_TODO_RULES:
                if f.rule in ONCE_PER_PROC_RULES:
                    key = (id(self.cur), f.rule)
                    if key in self.once_done:
                        continue
                    self.once_done.add(key)
                res.append("// TODO: [需改写] 第%d行 %s —— %s" % (f.line, f.title, f.advice))
        return res

    def put(self, s, items):
        if not items:
            return
        lvl0 = items[0][0]
        for msg in self.todo_lines(s):
            self.line(lvl0, msg)
            self.n_todo += 1
        for msg in self.notes:
            self.line(lvl0, "// TODO: [需复核] 第%d行 %s" % (s.lineno, msg))
            self.n_todo += 1
        self.notes = []
        for lv, tx in items[:-1]:
            self.line(lv, tx)
        lv, tx = items[-1]
        cm = (s.comment or "").strip()
        if cm:
            if tx.lstrip().startswith("//"):
                self.line(lv, tx)
                self.line(lv, "// " + cm)
            else:
                self.line(lv, tx + "  // " + cm)
        else:
            self.line(lv, tx)

    def blockers(self, s):
        res = []
        for f in self.fby.get(s.lineno, []):
            if f.tier != BLOCKER or f.rule in self.suppress:
                continue
            if f.rule == "userform" and f.line == 1 and self.mod.kind == "form" and f.title.startswith("整个模块"):
                continue
            res.append(f)
        return res

    def untranslatable(self, s, toks, reason=None):
        lvl = len(self.stack)
        if reason:
            self.notes.append(reason)
        items = [(lvl, "// 原 VBA：" + toks_text(toks))]
        if self.cur is not None:
            items.append((lvl, 'throw new Error("vba2jsa：原第%d行没法自动转换，见上方 TODO");' % s.lineno))
            self.n_throw += 1
        if not reason and not self.blockers(s) and s.lineno in self.todo_lines_done:
            self.notes.append("这一句没有自动转换，原样保留")
        self.put(s, items)

    # ---------- 表达式 ----------
    def parse(self, toks):
        return ExprParser(toks, self.with_vars[-1] if self.with_vars else None).parse_all()

    def expr(self, toks, ctx="value"):
        return self.emit(self.parse(toks), ctx)[0]

    def W(self, node, ctx, need):
        c, p = self.emit(node, ctx)
        return c if p >= need else "(" + c + ")"

    def E(self, node, ctx="value"):
        return self.emit(node, ctx)[0]

    def rangeish(self, n):
        if n.t == "brk":
            return bool(_ADDR_RE.fullmatch(n.a))
        if n.t == "id":
            low = n.a.lower()
            v = self.lookup(low)
            if v is not None:
                return v.kind == "range"
            return low in ("activecell", "selection") and low not in self.proc_names
        if n.t == "call":
            c = n.a
            if c.t == "id":
                low = c.a.lower()
                return low in ("range", "cells") and self.lookup(low) is None and low not in self.proc_names
            if c.t == "mem":
                return c.b.lower() in RANGE_MEMBERS
        if n.t == "mem":
            return n.b.lower() in ("currentregion", "usedrange", "mergearea")
        return False

    def _has_colon(self, node):
        return _contains(node, lambda x: x.t == "str" and ":" in x.a)

    def multi_range(self, node, lhs_is_array=False):
        """这个节点读出来是不是“一片单元格”的值（VBA 里是从 1 开始的二维数组）。"""
        if node.t == "mem" and node.b.lower() in ("value", "value2"):
            base = node.a
        elif self.rangeish(node):
            base = node
        else:
            return False
        w = base
        while w is not None:
            if w.t == "call":
                c = w.a
                nm = (c.a if c.t == "id" else c.b if c.t == "mem" else "").lower()
                if nm == "range" and (len(w.b) >= 2 or (w.b and w.b[0][1] is not None and self._has_colon(w.b[0][1]))):
                    return True
                if nm in ("resize",):
                    return True
                w = c.a if c.t == "mem" else None
            elif w.t == "mem":
                if w.b.lower() in MULTI_MEMBERS:
                    return True
                w = w.a
            elif w.t == "brk":
                return ":" in w.a
            elif w.t == "id":
                v = self.lookup(w.a.lower())
                return bool(v is not None and v.kind == "range" and lhs_is_array)
            else:
                return False
        return False

    def emit(self, node, ctx="value"):
        code, p = self._emit(node, ctx)
        if ctx in ("value", "lhs") and self.rangeish(node):
            code = (code if p >= P_CALL else "(" + code + ")") + (".Value2" if ctx == "lhs" else ".Value()")
            p = P_CALL
        return code, p

    def _emit(self, n, ctx):
        t = n.t
        if t == "num":
            return n.a, P_ATOM
        if t == "str":
            return js_str(n.a), P_ATOM
        if t == "raw":
            return n.a, P_ATOM
        if t == "date":
            return "vbx.CDate(%s)" % js_str(n.a), P_CALL
        if t == "brk":
            if _ADDR_RE.fullmatch(n.a):
                return "Range(%s)" % js_str(n.a), P_CALL
            raise ConvertError("[%s] 这种方括号写法转不了" % n.a)
        if t == "paren":
            return "(" + self.E(n.a) + ")", P_ATOM
        if t == "id":
            return self.e_id(n, ctx)
        if t == "un":
            return self.e_un(n)
        if t == "bin":
            return self.e_bin(n)
        if t == "new":
            return self.e_new(n.a), P_CALL
        if t == "mem":
            return self.e_mem(n, ctx)
        if t == "bang":
            self.notes.append("“!”写法（%s）转成了 .Item(\"%s\")，对象是记录集的要改成 .Fields.Item(...).Value" % (n.b, n.b))
            return "%s.Item(%s)" % (self.W(n.a, "obj", P_CALL), js_str(n.b)), P_CALL
        if t == "call":
            return self.e_call(n, ctx)
        raise ConvertError("看不懂的表达式")

    def e_id(self, n, ctx):
        name, low = n.a, n.a.lower()
        if self.is_func_name(low):
            return "__ret", P_ATOM
        if self.lookup(low) is not None:
            return js_ident(name), P_ATOM
        if low in CONSTS:
            return CONSTS[low], P_ATOM
        if low in NOARG_BUILTINS:
            return NOARG_BUILTINS[low], P_CALL
        if low in self.proc_names:
            return js_ident(self.proc_names[low]) + "()", P_CALL
        if low == "me":
            if not self.me_noted:
                self.me_noted = True
                self.notes.append("Me 转成了 this（本过程里的 Me 都一样）；JSA 里要换成具体对象，如 ActiveSheet 或 Sheets.Item(\"表名\")")
            return "this", P_ATOM
        if low == "err" and self.catch_mode:
            return "vbx.errNumber(__err)", P_CALL
        return js_ident(name), P_ATOM

    def e_un(self, n):
        op, x = n.a, n.b
        if op == "not":
            if x.t == "bin" and x.a == "is" and x.c.t == "id" and x.c.a.lower() == "nothing":
                return "%s != null" % self.W(x.b, "obj", P_EQ + 1), P_EQ
            return "!" + self.W(x, "value", P_UN), P_UN
        c = self.W(x, "value", P_UN)
        if op == "+":
            return c, P_UN
        return "-" + (" " if c.startswith("-") else "") + c, P_UN

    def _dateish(self, node):
        if node.t == "paren":
            return self._dateish(node.a)
        if node.t == "date":
            return True
        if node.t in ("id", "call"):
            nm = node.a if node.t == "id" else (node.a.a if node.a.t == "id" else None)
            if not isinstance(nm, str):
                return False
            v = self.lookup(nm.lower())
            if v is not None:
                return (v.vbtype or "").lower() == "date"
            return nm.lower() in DATE_FUNCS
        return False

    def _stringish(self, node):
        if node.t == "str":
            return True
        if node.t == "call" and node.a.t == "id" and node.a.a.lower() in STR_FUNCS and self.lookup(node.a.a.lower()) is None:
            return True
        if node.t == "id":
            v = self.lookup(node.a.lower())
            return v is not None and (v.vbtype or "").lower() == "string"
        if node.t == "paren":
            return self._stringish(node.a)
        if node.t == "bin" and node.a == "&":
            return True
        return False

    def _plain_ok(self, node):
        """拼接时不用 vbx.CStr 包一层的：字面量、声明了类型的标量变量、字符串函数结果。"""
        if node.t in ("str", "num") or self._stringish(node):
            return True
        if node.t == "id":
            v = self.lookup(node.a.lower())
            if v is not None and v.kind == "scalar":
                return True
            if node.a.lower() in CONSTS:
                return True
        if node.t == "paren" and node.a.t == "bin" and node.a.a in ("+", "-", "*", "/"):
            return True
        if node.t == "call" and node.a.t == "id" and node.a.a.lower() in (
                "len", "instr", "instrrev", "clng", "cint", "cdbl", "round", "ubound", "lbound", "val", "year",
                "month", "day", "abs", "int", "fix"):
            return True
        return False

    def e_bin(self, n):
        op, l, r = n.a, n.b, n.c
        if op in ("and", "or"):
            jop, p = ("&&", P_AND) if op == "and" else ("||", P_OR)
            return "%s %s %s" % (self.W(l, "value", p), jop, self.W(r, "value", p + 1)), p
        if op in ("xor", "eqv", "imp"):
            return "vbx.%s(%s, %s)" % (op.capitalize(), self.E(l), self.E(r)), P_CALL
        if op == "is":
            if r.t == "id" and r.a.lower() == "nothing":
                return "%s == null" % self.W(l, "obj", P_EQ + 1), P_EQ
            return "%s === %s" % (self.W(l, "obj", P_EQ + 1), self.W(r, "obj", P_EQ + 1)), P_EQ
        if op == "like":
            return "vbx.Like(%s, %s)" % (self.E(l), self.E(r)), P_CALL
        if op in ("=", "<>"):
            for a, b in ((l, r), (r, l)):
                if b.t == "str" and b.a == "":
                    c = "vbx.isBlank(%s)" % self.E(a)
                    return (c, P_CALL) if op == "=" else ("!" + c, P_UN)
            return "%s %s %s" % (self.W(l, "value", P_EQ + 1), "==" if op == "=" else "!=",
                                 self.W(r, "value", P_EQ + 1)), P_EQ
        if op in ("<", ">", "<=", ">="):
            return "%s %s %s" % (self.W(l, "value", P_REL + 1), op, self.W(r, "value", P_REL + 1)), P_REL
        if op == "&":
            parts = []

            def flat(x):
                if x.t == "bin" and x.a == "&":
                    flat(x.b)
                    flat(x.c)
                else:
                    parts.append(x)
            flat(n)
            codes = []
            for x in parts:
                if self._plain_ok(x):
                    codes.append(self.W(x, "value", P_ADD + 1))
                else:
                    codes.append("vbx.CStr(%s)" % self.E(x))
            sflags = [self._stringish(x) or not self._plain_ok(x) for x in parts]
            if not (sflags[0] or (len(sflags) > 1 and sflags[1])):
                codes[0] = "String(%s)" % self.E(parts[0])
            return " + ".join(codes), P_ADD
        if op in ("+", "-"):
            if self._dateish(l) or self._dateish(r):
                return "vbx.%s(%s, %s)" % ("datePlus" if op == "+" else "dateMinus", self.E(l), self.E(r)), P_CALL
            return "%s %s %s" % (self.W(l, "value", P_ADD), op, self.W(r, "value", P_ADD + 1)), P_ADD
        if op in ("*", "/", "mod"):
            return "%s %s %s" % (self.W(l, "value", P_MUL), "%" if op == "mod" else op,
                                 self.W(r, "value", P_MUL + 1)), P_MUL
        if op == "\\":
            return "Math.trunc(%s / %s)" % (self.W(l, "value", P_MUL), self.W(r, "value", P_MUL + 1)), P_CALL
        if op == "^":
            return "Math.pow(%s, %s)" % (self.E(l), self.E(r)), P_CALL
        raise ConvertError("不认识的运算符 %s" % op)

    def e_new(self, tname):
        low = tname.lower()
        if low == "collection":
            return "new vbx.Collection()"
        if low in ("dictionary", "scripting.dictionary"):
            return "new vbx.Dictionary()"
        if low in ("regexp", "vbscript_regexp_55.regexp"):
            return "new vbx.RegExp()"
        self.notes.append("New %s：如果它是类模块，要先把类模块改写成 JS class" % tname)
        return "new %s()" % js_ident(tname.split(".")[-1])

    def e_mem(self, n, ctx):
        obj, name = n.a, n.b
        low = name.lower()
        if self.catch_mode and obj.t == "id" and obj.a.lower() == "err":
            if low == "description":
                return "__err.message", P_CALL
            if low == "number":
                return "vbx.errNumber(__err)", P_CALL
        oc = self.W(obj, "obj", P_CALL)
        if low == "value":
            return oc + (".Value2" if ctx == "lhs" else ".Value()"), P_CALL
        if low in NOARG_METHODS and ctx != "lhs":
            return "%s.%s()" % (oc, name), P_CALL
        return "%s.%s" % (oc, name), P_CALL

    def args_js(self, args, ctx="arg", method=None):
        if any(nm for nm, _ in args):
            return self._named_args(args, ctx, method)
        codes = ["undefined" if x is None else self.E(x, ctx) for _, x in args]
        while codes and codes[-1] == "undefined":
            codes.pop()
        return ", ".join(codes)

    def _named_args(self, args, ctx, method):
        names = [nm for nm, _ in args if nm]
        sig = None
        for cand in NAMED_SIGS.get(method or "", []):
            low = [c.lower() for c in cand]
            if all(nm.lower() in low for nm in names):
                sig = cand
                break
        if sig is None:
            self.notes.append("命名参数（%s）按原来的顺序排了，不一定对：要对照 JSA 文档改成位置参数" % "、".join(names))
            return ", ".join("/*%s:=*/ %s" % (nm, self.E(x, ctx)) if nm else ("undefined" if x is None else self.E(x, ctx))
                             for nm, x in args)
        slots = {}
        pos = 0
        for nm, x in args:
            if nm:
                slots[[c.lower() for c in sig].index(nm.lower())] = (sig[[c.lower() for c in sig].index(nm.lower())], x)
            else:
                slots[pos] = (None, x)
                pos += 1
        last = max(slots) if slots else -1
        codes = []
        for k in range(last + 1):
            if k not in slots or slots[k][1] is None:
                codes.append("undefined")
            else:
                nm, x = slots[k]
                codes.append(("/*%s*/ " % nm if nm else "") + self.E(x, ctx))
        self.notes.append("命名参数（%s）已按 Excel 的参数顺序改成位置参数，请在 WPS 里实测" % "、".join(names))
        return ", ".join(codes)

    def e_call(self, n, ctx):
        callee, args = n.a, n.b
        if callee.t == "id":
            name, low = callee.a, callee.a.lower()
            v = self.lookup(low)
            if v is not None:
                if v.kind in ("dict", "coll", "object", "range"):
                    return "%s.Item(%s)" % (js_ident(name), self.args_js(args, "value")), P_CALL
                if any(x is None or nm for nm, x in args) or not args:
                    raise ConvertError("数组下标写法看不懂")
                return js_ident(name) + "".join("[%s]" % self.E(x) for _, x in args), P_CALL
            if low in self.proc_names or self.is_func_name(low):
                return "%s(%s)" % (js_ident(self.proc_names.get(low, name)), self.args_js(args, "arg")), P_CALL
            b = self.e_builtin(low, name, args)
            if b is not None:
                return b
            if low in ITEM_GLOBALS:
                return "%s.Item(%s)" % (name, self.args_js(args, "value")), P_CALL
            if low == "range":
                return "Range(%s)" % self.args_js(args, "arg"), P_CALL
            if low in ("intersect", "union"):
                return "Application.%s(%s)" % (name[0].upper() + name[1:], self.args_js(args, "arg")), P_CALL
            return "%s(%s)" % (js_ident(name), self.args_js(args, "arg", low)), P_CALL
        if callee.t == "mem":
            mname, mlow = callee.b, callee.b.lower()
            oc = self.W(callee.a, "obj", P_CALL)
            if mlow in ITEM_MEMBERS:
                return "%s.%s.Item(%s)" % (oc, mname, self.args_js(args, "value")), P_CALL
            return "%s.%s(%s)" % (oc, mname, self.args_js(args, "arg", mlow)), P_CALL
        if callee.t == "call":
            if not args or any(x is None or nm for nm, x in args):
                raise ConvertError("看不懂的连续调用")
            return self.W(callee, "obj", P_CALL) + "".join("[%s]" % self.E(x) for _, x in args), P_CALL
        raise ConvertError("看不懂的调用写法")

    def e_builtin(self, low, name, args):
        if low in ("msgbox", "inputbox"):
            return "%s(%s)" % (NATIVE[low], self.args_js(args, "value", low)), P_CALL
        if low not in NATIVE and low not in VBX_FUNCS and low not in (
                "array", "iif", "ismissing", "rnd", "createobject", "now", "date", "time", "timer", "doevents"):
            return None
        if any(nm for nm, _ in args):
            raise ConvertError("内置函数 %s 用了命名参数" % name)
        if low == "createobject":
            pid = args[0][1] if args else None
            if pid is not None and pid.t == "str":
                p = pid.a.lower()
                if p == "scripting.dictionary":
                    self.notes.append("CreateObject(\"Scripting.Dictionary\") 换成了 vbx.Dictionary（JS 实现）")
                    return "new vbx.Dictionary()", P_CALL
                if p == "vbscript.regexp":
                    self.notes.append("CreateObject(\"VBScript.RegExp\") 换成了 vbx.RegExp（JS 实现，用的是 JS 正则语法）")
                    return "new vbx.RegExp()", P_CALL
            raise ConvertError("CreateObject 在国产 Linux 版 WPS 上不能用")
        a = ["undefined" if x is None else self.E(x) for _, x in args]
        if low == "format":
            f = args[1][1] if len(args) > 1 else None
            ok = f is None or (f.t == "str" and (re.fullmatch(r'[#0,.%"]+', f.a) or f.a.lower() in _FMT_NAMED
                                                    or _FMT_DATE_RE.fullmatch(f.a)))
            if not ok:
                self.notes.append("Format 的格式串 vbx.Format 不一定支持（只支持 0.00、#,##0、0%%、yyyy-mm-dd hh:nn:ss 这类），请核对：%s"
                                  % (js_str(f.a) if f.t == "str" else "（变量）"))
        if low == "array":
            return "[%s]" % ", ".join(a), P_ATOM
        if low == "iif":
            if len(a) != 3:
                raise ConvertError("IIf 参数不是 3 个")
            return "(%s ? %s : %s)" % tuple(a), P_ATOM
        if low == "ismissing":
            return "(%s === undefined)" % a[0], P_ATOM
        if low in NOARG_BUILTINS:
            return NOARG_BUILTINS[low], P_CALL
        if low == "doevents":
            return "0", P_ATOM
        if low in NATIVE:
            return "%s(%s)" % (NATIVE[low], ", ".join(a)), P_CALL
        return "vbx.%s(%s)" % (VBX_FUNCS[low], ", ".join(a)), P_CALL

    # ---------- 语句 ----------
    def run(self):
        self.prepass()
        for idx, s in enumerate(self.stmts):
            self.idx = idx
            if idx in self.hoisted:
                continue
            self.cur = self.stmt_proc[idx]
            self.handle(s)
        while self.stack:
            e = self.stack.pop()
            if e["t"] in ("type", "enum"):
                continue
            self.line(len(self.stack), "}  // TODO: 原 VBA 少了结束语句（End Sub/End If 等），转换器补的括号")
            self.n_todo += 1
        return "\n".join(self.out).rstrip() + "\n"

    def handle(self, s):
        self.notes = []
        self.suppress = set()
        toks = s.toks
        if s.label is not None and not re.fullmatch(r"\d+", s.label):
            self.on_label(s)
        if not toks:
            if s.label is not None:
                if s.comment:
                    self.line(len(self.stack), "// " + s.comment.strip())
                return
            if s.comment is not None:
                self.line(len(self.stack), ("// " + s.comment.strip()) if s.comment.strip() else "//")
            else:
                self.line(0, "")
            return
        try:
            self.stmt(s, toks)
        except ConvertError as ex:
            self.untranslatable(s, toks, "转换器看不懂这一句（%s），原样保留" % ex)
        except Exception as ex:  # 转换器自己的毛病：这一句原样保留，不影响别的
            self.untranslatable(s, toks, "转换器处理这一句时出错（%s: %s），原样保留" % (type(ex).__name__, ex))

    def on_label(self, s):
        top = self.stack[-1] if self.stack else None
        if top is not None and top["t"] == "try" and s.label.lower() == top["label"]:
            self.line(len(self.stack) - 1, "} catch (__err) {  // 原错误处理标签 %s:" % s.label)
            top["t"] = "catch"
            self.catch_mode = True
        else:
            self.line(len(self.stack), "// 标签 %s:（JS 没有 GoTo，跳到这里的地方已标 TODO）" % s.label)

    def stmt(self, s, toks):
        top = self.stack[-1]["t"] if self.stack else None
        k0 = toks[0].low if toks[0].kind == "id" else toks[0].val
        lvl = len(self.stack)
        if top == "type":
            if k0 == "end" and _is_kw(toks[1] if len(toks) > 1 else None, "type"):
                self.stack.pop()
                self.put(s, [(len(self.stack), "// End Type")])
            else:
                self.put(s, [(lvl, "// " + toks_text(toks))])
            return
        if top == "enum":
            if k0 == "end" and _is_kw(toks[1] if len(toks) > 1 else None, "enum"):
                self.stack.pop()
                self.put(s, [(len(self.stack), "// End Enum")])
                return
            e = self.stack[-1]
            name = js_ident(toks[0].val)
            if len(toks) > 2 and _is_op(toks[1], "="):
                val = self.expr(toks[2:])
            else:
                val = e["next"]
            e["next"] = "%s + 1" % name
            self.put(s, [(lvl - 1, "const %s = %s;" % (name, val))])
            return
        hdr = parse_proc_header(toks)
        if hdr:
            return self.h_proc(s, hdr)
        if k0 == "#":
            return self.put(s, [(lvl, "// " + toks_text(toks) + "（条件编译，JS 没有，见 TODO）")])
        if k0 == "end" and len(toks) > 1 and _is_kw(toks[1], "sub", "function", "property"):
            return self.h_end_proc(s)
        if k0 == "option":
            if _is_kw(toks[1] if len(toks) > 1 else None, "explicit"):
                return self.put(s, [(lvl, "// Option Explicit（JS 里不需要）")])
            return self.put(s, [(lvl, "// " + toks_text(toks))])
        # 类型/枚举定义
        i0 = 1 if _is_kw(toks[0], "public", "private") and len(toks) > 1 else 0
        if _is_kw(toks[i0], "type") and len(toks) == i0 + 2:
            self.notes.append("自定义类型 Type %s 没有转换，改成普通对象 {字段: 值}" % toks[i0 + 1].val)
            self.put(s, [(lvl, "// " + toks_text(toks))])
            self.stack.append({"t": "type"})
            return
        if _is_kw(toks[i0], "enum") and len(toks) == i0 + 2:
            self.put(s, [(lvl, "// Enum %s（枚举值转成了下面的常量）" % toks[i0 + 1].val)])
            self.stack.append({"t": "enum", "next": "0"})
            return
        dr = decl_rest(toks)
        cr = const_rest(toks)
        if dr or cr is not None:
            return self.h_decl(s, toks, lvl)
        bl = self.blockers(s)
        if bl and all(f.rule == "createobject" and f.title.startswith("CreateObject 本身") for f in bl):
            self.suppress.add("createobject")
        structural = k0 in ("end", "elseif", "else", "select", "case", "for", "next", "do", "loop", "while", "wend",
                            "with", "exit", "on") or (k0 == "if" and toks[-1].kind == "id" and toks[-1].low == "then")
        if not structural and self.blockers(s):
            return self.untranslatable(s, toks)
        h = getattr(self, "h_" + k0, None) if toks[0].kind == "id" and k0 in (
            "if", "elseif", "else", "end", "select", "case", "for", "next", "do", "loop", "while", "wend", "with",
            "exit", "on", "resume", "goto", "gosub", "return", "call", "set", "let", "redim", "erase", "debug",
            "doevents", "beep", "stop", "randomize", "declare", "lset", "rset", "implements", "event",
            "raiseevent") else None
        if h is not None:
            return h(s, toks, lvl)
        return self.h_general(s, toks, lvl)

    # 过程
    def h_proc(self, s, hdr):
        p = self.stmt_proc[self.idx]
        self.cur = p
        self.counter = 0
        self.catch_mode = False
        self.with_vars = []
        self.me_noted = False
        lvl = len(self.stack)
        name = js_ident(hdr["name"])
        if hdr["kind"] == "property":
            self.notes.append("类模块的 Property %s %s 先转成了普通函数 %s_%s，要手工改写成 class 的 get/set"
                              % (hdr["acc"].capitalize(), hdr["name"], hdr["acc"], hdr["name"]))
            name = "%s_%s" % (hdr["acc"], hdr["name"])
        if "static" in hdr["mods"]:
            self.notes.append("Static 过程：里面的局部变量在 JS 里不会保留上次的值")
        params = []
        for pp in hdr["params"]:
            nm = js_ident(pp["name"])
            if pp["paramarray"]:
                params.append("..." + nm)
            elif pp["default"]:
                params.append("%s = %s" % (nm, self.expr(pp["default"])))
            elif pp["optional"] and default_init(pp["type"]):
                params.append("%s = %s" % (nm, default_init(pp["type"])))   # VBA 里带类型的可选参数默认是 0/""/False
            else:
                params.append(nm)
        items = [(lvl, "function %s(%s) {" % (name, ", ".join(params)))]
        if p["returns"]:
            init = default_init(hdr["rettype"])
            items.append((lvl + 1, "let __ret%s;  // 函数返回值（VBA 里给函数名赋值）" % (" = " + init if init else "")))
        self.put(s, items)
        self.stack.append({"t": "proc"})
        for hidx in p["hoist"]:
            hs = self.stmts[hidx]
            self.notes = []
            self.suppress = set()
            try:
                self.h_decl(hs, hs.toks, lvl + 1)
            except ConvertError as ex:
                self.untranslatable(hs, hs.toks, "声明看不懂（%s）" % ex)
        if p["implicit"]:
            self.line(lvl + 1, "let %s;  // 原代码没有 Dim 的变量，转换时补上" % ", ".join(js_ident(x) for x in p["implicit"]))

    def h_end_proc(self, s):
        items = []
        while self.stack and self.stack[-1]["t"] != "proc":
            e = self.stack.pop()
            lv = len(self.stack)
            if e["t"] == "try":
                items += [(lv, "} catch (__err) {"), (lv + 1, "// TODO: 没找到 On Error GoTo 指向的标签，错误处理要手工补"),
                          (lv, "}")]
                self.n_todo += 1
            elif e["t"] == "catch":
                items.append((lv, "}"))
            elif e["t"] in ("type", "enum"):
                continue
            else:
                items.append((lv, "}  // TODO: 这里原 VBA 少了 End If/Next/Loop 之类的结束语句，转换器补的括号"))
                self.n_todo += 1
        if self.cur is not None and self.cur["returns"]:
            items.append((len(self.stack), "return __ret;"))
        if self.stack:
            self.stack.pop()
        items.append((len(self.stack), "}"))
        self.put(s, items)
        self.cur = None
        self.catch_mode = False
        self.with_vars = []

    # 声明
    def h_decl(self, s, toks, lvl):
        cr = const_rest(toks)
        items = []
        if cr is not None:
            for part in _split_top(cr, (",",)):
                if not part or part[0].kind != "id":
                    raise ConvertError("Const 写法看不懂")
                k = 1
                if k < len(part) and _is_kw(part[k], "as"):
                    while k < len(part) and not _is_op(part[k], "="):
                        k += 1
                if k >= len(part) or not _is_op(part[k], "="):
                    raise ConvertError("Const 缺等号")
                items.append((lvl, "const %s = %s;" % (js_ident(part[0].val), self.expr(part[k + 1:]))))
            return self.put(s, items)
        kw, rest = decl_rest(toks)
        jkw = "var" if self.cur is None and kw in ("public", "global") else "let"
        if kw == "static":
            pass
        for d in parse_decl_parts(rest):
            nm = js_ident(d["name"])
            if d["bounds"] is not None:
                if not d["bounds"]:
                    init = "[]"
                else:
                    init = "vbx.dim(%s)" % ", ".join(self._bound(lo, hi) for lo, hi in d["bounds"])
            elif d["new"]:
                init = self.e_new(d["type"])
            elif (d["type"] or "").lower() in self.user_types:
                init = "{}"
            else:
                init = default_init(d["type"])
            items.append((lvl, "%s %s%s;" % (jkw, nm, " = " + init if init else "")))
        self.put(s, items)

    def _bound(self, lo, hi):
        h = self.expr(hi)
        if lo is None:
            return h
        return "[%s, %s]" % (self.expr(lo), h)

    # If
    def _cond(self, toks):
        if not toks:
            raise ConvertError("条件是空的")
        return self.expr(toks)

    def h_if(self, s, toks, lvl):
        ti = _find_top(toks, "then")
        if ti is None:
            raise ConvertError("If 后面找不到 Then")
        if ti == len(toks) - 1:
            cond = self._cond(toks[1:ti])
            self.put(s, [(lvl, "if (%s) {" % cond)])
            self.stack.append({"t": "if"})
            return
        self.put(s, [(lvl + rl, tx) for rl, tx in self.single_if(s, toks)])

    def single_if(self, s, toks):
        ti = _find_top(toks, "then")
        if ti is None:
            raise ConvertError("If 后面找不到 Then")
        cond = self._cond(toks[1:ti])
        rest = toks[ti + 1:]
        if _is_kw(rest[0], "if"):
            then_part, else_part = rest, None
        else:
            ei = _find_top(rest, "else")
            then_part, else_part = (rest, None) if ei is None else (rest[:ei], rest[ei + 1:])
        tl = self.simple_seq(s, then_part)
        el = self.simple_seq(s, else_part) if else_part else None
        one = len(tl) == 1 and not tl[0][1].startswith("//") and (el is None or (len(el) == 1 and not el[0][1].startswith("//")))
        if one:
            txt = "if (%s) { %s }" % (cond, tl[0][1])
            if el:
                txt += " else { %s }" % el[0][1]
            return [(0, txt)]
        res = [(0, "if (%s) {" % cond)] + [(rl + 1, tx) for rl, tx in tl]
        if el is not None:
            res += [(0, "} else {")] + [(rl + 1, tx) for rl, tx in el]
        res.append((0, "}"))
        return res

    def simple_seq(self, s, toks):
        res = []
        for part in _split_top(toks, (":",)):
            if not part:
                continue
            if len(part) == 1 and part[0].kind == "num":
                self.notes.append("Then %s 是跳到行号，JS 没有 GoTo，要手工改写" % part[0].val)
                res += [(0, "// 原 VBA：GoTo " + part[0].val), (0, 'throw new Error("vba2jsa：原第%d行 GoTo 没法自动转换");' % s.lineno)]
                self.n_throw += 1
                continue
            res += self.simple(s, part)
        return res

    def simple(self, s, toks):
        """单行 If 里的简单语句 → [(相对缩进, 代码)]"""
        if _is_kw(toks[0], "if"):
            return self.single_if(s, toks)
        k0 = toks[0].low if toks[0].kind == "id" else toks[0].val
        if k0 == "exit":
            return [(0, self._exit(toks))]
        if k0 == "goto" and self._goto_simple(toks) is not None:
            return [(0, self._goto_simple(toks))]
        if k0 in ("goto", "gosub", "return", "resume"):
            self.notes.append("%s 没法自动转换：JS 没有 GoTo，改成 if/else、continue/break 或拆函数" % toks_text(toks))
            self.n_throw += 1
            return [(0, "// 原 VBA：" + toks_text(toks)), (0, 'throw new Error("vba2jsa：原第%d行 %s 没法自动转换");' % (s.lineno, toks[0].val))]
        if k0 in ("doevents", "beep", "randomize"):
            return [(0, "// %s（JS 宏里不需要）" % toks[0].val)]
        if k0 == "call":
            return [(0, self._call_stmt(toks[1:]))]
        if k0 in ("set", "let"):
            return [(0, self._assign_or_call(toks[1:], True))]
        if k0 == "debug":
            return [(0, self._debug(toks))]
        if k0 == "redim":
            return [(0, x) for x in self._redim(toks)]
        return [(0, self._assign_or_call(toks, False))]

    def h_elseif(self, s, toks, lvl):
        ti = _find_top(toks, "then")
        if ti is None:
            raise ConvertError("ElseIf 后面找不到 Then")
        if not self.stack or self.stack[-1]["t"] != "if":
            raise ConvertError("ElseIf 前面没有对应的 If")
        self.put(s, [(lvl - 1, "} else if (%s) {" % self._cond(toks[1:ti]))])

    def h_else(self, s, toks, lvl):
        if len(toks) > 1:
            raise ConvertError("Else 后面还有语句")
        if not self.stack or self.stack[-1]["t"] != "if":
            raise ConvertError("Else 前面没有对应的 If")
        self.put(s, [(lvl - 1, "} else {")])

    def _close(self, s, kinds, what):
        if not self.stack or self.stack[-1]["t"] not in kinds:
            raise ConvertError("%s 前面没有对应的开头" % what)
        self.stack.pop()
        return (len(self.stack), "}")

    def h_end(self, s, toks, lvl):
        if len(toks) == 1:
            self.notes.append("End 会结束整个宏；JS 里只能结束当前函数")
            return self.put(s, [(lvl, "return;")])
        w = toks[1].low
        if w == "if":
            return self.put(s, [self._close(s, ("if",), "End If")])
        if w == "select":
            items = []
            if self.stack and self.stack[-1]["t"] == "case":
                items.append(self._close(s, ("case",), "End Select"))
            items.append(self._close(s, ("select",), "End Select"))
            return self.put(s, items)
        if w == "with":
            item = self._close(s, ("with",), "End With")
            if self.with_vars:
                self.with_vars.pop()
            return self.put(s, [(item[0], "}  // End With")])
        raise ConvertError("不认识的 End %s" % toks[1].val)

    # Select Case
    def h_select(self, s, toks, lvl):
        if len(toks) < 3 or not _is_kw(toks[1], "case"):
            raise ConvertError("Select 写法看不懂")
        self.counter += 1
        v = "__s%d" % self.counter
        code = self.expr(toks[2:])
        self.put(s, [(lvl, "{"), (lvl + 1, "let %s = %s;  // Select Case" % (v, code))])
        self.stack.append({"t": "select", "v": v, "true": code == "true"})

    def h_case(self, s, toks, lvl):
        if not self.stack or self.stack[-1]["t"] not in ("select", "case"):
            raise ConvertError("Case 前面没有 Select Case")
        first = self.stack[-1]["t"] == "select"
        sel = self.stack[-1] if first else self.stack[-2]
        v = N("raw", sel["v"])
        if len(toks) > 1 and _is_kw(toks[1], "else"):
            cond = "true"
            head = "if (true) {" if first else "} else {"
        else:
            conds = []
            for item in _split_top(toks[1:], (",",)):
                if not item:
                    raise ConvertError("Case 条件是空的")
                if _is_kw(item[0], "is"):
                    if len(item) < 3 or item[1].kind != "op":
                        raise ConvertError("Case Is 写法看不懂")
                    node = N("bin", item[1].val, v, self.parse(item[2:]))
                else:
                    ti = _find_top(item, "to")
                    if ti is not None:
                        node = N("bin", "and", N("bin", ">=", v, self.parse(item[:ti])),
                                 N("bin", "<=", v, self.parse(item[ti + 1:])))
                    elif sel.get("true"):
                        node = self.parse(item)          # Select Case True：每个 Case 本身就是条件
                    else:
                        node = N("bin", "=", v, self.parse(item))
                conds.append(node)
            node = conds[0]
            for c in conds[1:]:
                node = N("bin", "or", node, c)
            cond = self.E(node)
            head = ("if (%s) {" if first else "} else if (%s) {") % cond
        if first:
            self.put(s, [(lvl, head)])
            self.stack.append({"t": "case"})
        else:
            self.put(s, [(lvl - 1, head)])

    # 循环
    def h_for(self, s, toks, lvl):
        if len(toks) > 1 and _is_kw(toks[1], "each"):
            ii = _find_top(toks, "in")
            if ii is None or ii != 3:
                raise ConvertError("For Each 写法看不懂")
            var = self._plain_var(toks[2].val)
            coll = self.expr(toks[ii + 1:], "obj")
            self.put(s, [(lvl, "for (%s of vbx.each(%s)) {" % (var, coll))])
            self.stack.append({"t": "for"})
            return
        eq = 2 if len(toks) > 2 and _is_op(toks[2], "=") else None
        ti = _find_top(toks, "to")
        if eq is None or ti is None:
            raise ConvertError("For 写法看不懂")
        si = _find_top(toks, "step", ti)
        var = self._plain_var(toks[1].val)
        start = self.expr(toks[3:ti])
        end_toks = toks[ti + 1:si] if si is not None else toks[ti + 1:]
        end_node = self.parse(end_toks)
        end = self.E(end_node)
        items = []
        if not re.fullmatch(r"-?[\w.]+", end):
            self.counter += 1
            ev = "__to%d" % self.counter
            items.append((lvl, "const %s = %s;  // VBA 只在循环开始时算一次终值" % (ev, end)))
            end = ev
        if si is None:
            cond, inc = "%s <= %s" % (var, end), "%s++" % var
        else:
            st_node = self.parse(toks[si + 1:])
            lit = st_node.a if st_node.t == "num" else (
                "-" + st_node.b.a if st_node.t == "un" and st_node.a == "-" and st_node.b.t == "num" else None)
            if lit is not None:
                val = float(lit) if not lit.lstrip("-").startswith("0x") else int(lit, 16)
                if val >= 0:
                    cond = "%s <= %s" % (var, end)
                    inc = "%s++" % var if val == 1 else "%s += %s" % (var, lit)
                else:
                    cond = "%s >= %s" % (var, end)
                    inc = "%s--" % var if val == -1 else "%s -= %s" % (var, lit.lstrip("-"))
            else:
                self.counter += 1
                sv = "__st%d" % self.counter
                items.append((lvl, "const %s = %s;" % (sv, self.E(st_node))))
                cond = "(%s >= 0 ? %s <= %s : %s >= %s)" % (sv, var, end, var, end)
                inc = "%s += %s" % (var, sv)
        items.append((lvl, "for (%s = %s; %s; %s) {" % (var, start, cond, inc)))
        self.put(s, items)
        self.stack.append({"t": "for"})

    def h_next(self, s, toks, lvl):
        n = max(1, len([p for p in _split_top(toks[1:], (",",)) if p]))
        items = [self._close(s, ("for",), "Next") for _ in range(n)]
        self.put(s, items)

    def h_do(self, s, toks, lvl):
        if len(toks) == 1:
            self.put(s, [(lvl, "do {")])
            self.stack.append({"t": "do", "cond": False})
            return
        w = toks[1].low if toks[1].kind == "id" else ""
        if w not in ("while", "until"):
            raise ConvertError("Do 写法看不懂")
        c = self._cond(toks[2:])
        self.put(s, [(lvl, ("while (%s) {" if w == "while" else "while (!(%s)) {") % c)])
        self.stack.append({"t": "do", "cond": True})

    def h_loop(self, s, toks, lvl):
        if not self.stack or self.stack[-1]["t"] != "do":
            raise ConvertError("Loop 前面没有 Do")
        e = self.stack.pop()
        lv = len(self.stack)
        if len(toks) == 1:
            return self.put(s, [(lv, "}" if e["cond"] else "} while (true);")])
        w = toks[1].low if toks[1].kind == "id" else ""
        if w not in ("while", "until") or e["cond"]:
            self.stack.append(e)
            raise ConvertError("Loop 写法看不懂")
        c = self._cond(toks[2:])
        self.put(s, [(lv, ("} while (%s);" if w == "while" else "} while (!(%s));") % c)])

    def h_while(self, s, toks, lvl):
        self.put(s, [(lvl, "while (%s) {" % self._cond(toks[1:]))])
        self.stack.append({"t": "while"})

    def h_wend(self, s, toks, lvl):
        self.put(s, [self._close(s, ("while",), "Wend")])

    def h_with(self, s, toks, lvl):
        obj = self.expr(toks[1:], "obj")
        self.counter += 1
        v = "__w%d" % self.counter
        self.put(s, [(lvl, "{"), (lvl + 1, "let %s = %s;  // With" % (v, obj))])
        self.stack.append({"t": "with"})
        self.with_vars.append(v)

    def _plain_var(self, name):
        if self.is_func_name(name.lower()):
            return "__ret"
        return js_ident(name)

    def _exit(self, toks):
        w = toks[1].low if len(toks) > 1 and toks[1].kind == "id" else ""
        if w == "sub":
            return "return;"
        if w in ("function", "property"):
            return "return __ret;" if self.cur is not None and self.cur["returns"] else "return;"
        if w in ("for", "do"):
            return "break;"
        raise ConvertError("Exit 写法看不懂")

    def h_exit(self, s, toks, lvl):
        self.put(s, [(lvl, self._exit(toks))])

    # 错误处理和跳转
    def h_on(self, s, toks, lvl):
        txt = toks_text(toks)
        if len(toks) >= 3 and _is_kw(toks[1], "error"):
            if _is_kw(toks[2], "resume"):
                self.put(s, [(lvl, "// On Error Resume Next（已去掉：JS 没有，出错会直接停下，见 TODO）")])
                return
            if _is_kw(toks[2], "goto") and len(toks) == 4:
                target = toks[3].val
                if target in ("0", "-1"):
                    self.suppress.add("onerror")
                    self.put(s, [(lvl, "// %s（恢复默认报错，JS 不需要）" % txt)])
                    return
                c = self.cur
                if c is not None and target.lower() in c["labels"] and not c["try_used"] \
                        and self.stack and self.stack[-1]["t"] == "proc":
                    c["try_used"] = True
                    self.suppress.add("onerror")
                    self.notes.append("%s 已改成 try/catch：标签 %s 后面的错误处理代码放进了 catch，请复核" % (txt, target))
                    self.put(s, [(lvl, "try {")])
                    self.stack.append({"t": "try", "label": target.lower()})
                    return
                self.put(s, [(lvl, "// " + txt + "（没能自动改成 try/catch，见 TODO）")])
                return
        self.untranslatable(s, toks, "%s 没法自动转换" % txt)

    def h_resume(self, s, toks, lvl):
        self.notes.append("%s：JS 的 catch 里没有“回到出错处继续”，要按业务逻辑改写" % toks_text(toks))
        self.put(s, [(lvl, "// 原 VBA：" + toks_text(toks))])

    def _goto_simple(self, toks):
        """GoTo 标签，标签紧挨着 Next（→ continue）或 End Sub/Function（→ return）时能直接转。"""
        if len(toks) != 2 or toks[0].low != "goto" or self.cur is None:
            return None
        kind = self.cur["label_next"].get(toks[1].val.lower())
        if kind == "next":
            for e in reversed(self.stack):
                if e["t"] in ("for", "do", "while"):
                    if e["t"] == "for":
                        self.suppress.add("goto")
                        self.notes.append("%s 改成了 continue（标签就在 Next 前面），请复核" % toks_text(toks))
                        return "continue;"
                    return None
            return None
        if kind == "end":
            self.suppress.add("goto")
            self.notes.append("%s 改成了 return（标签就在过程末尾），请复核" % toks_text(toks))
            return "return __ret;" if self.cur["returns"] else "return;"
        return None

    def h_goto(self, s, toks, lvl):
        js = self._goto_simple(toks)
        if js is not None:
            return self.put(s, [(lvl, js)])
        covered = any(f.rule == "goto" for f in self.fby.get(s.lineno, []))
        self.untranslatable(s, toks, None if covered else "%s：JS 没有 GoTo，改成 if/else、continue/break 或拆成小函数" % toks_text(toks))

    h_gosub = h_goto
    h_return = h_goto

    def h_declare(self, s, toks, lvl):
        self.notes.append("Windows API 声明在国产 Linux 上不存在")
        self.put(s, [(lvl, "// 原 VBA：" + toks_text(toks))])

    def h_implements(self, s, toks, lvl):
        self.notes.append("%s：类模块写法，要手工改写成 JS class" % toks_text(toks))
        self.put(s, [(lvl, "// 原 VBA：" + toks_text(toks))])

    h_event = h_implements

    def h_raiseevent(self, s, toks, lvl):
        self.untranslatable(s, toks, "RaiseEvent：事件要改成回调函数")

    def h_lset(self, s, toks, lvl):
        self.untranslatable(s, toks, "LSet/RSet 定长字符串赋值，要手工改写（如 padEnd/padStart）")

    h_rset = h_lset

    # 简单语句
    def h_doevents(self, s, toks, lvl):
        self.put(s, [(lvl, "// %s（JS 宏里不需要，已去掉）" % toks[0].val)])

    h_beep = h_doevents
    h_randomize = h_doevents

    def h_stop(self, s, toks, lvl):
        self.put(s, [(lvl, "debugger;")])

    def h_call(self, s, toks, lvl):
        self.put(s, [(lvl, self._call_stmt(toks[1:]))])

    def h_set(self, s, toks, lvl):
        self.put(s, [(lvl, self._assign_or_call(toks[1:], True))])

    h_let = h_set

    def h_debug(self, s, toks, lvl):
        self.put(s, [(lvl, self._debug(toks))])

    def h_redim(self, s, toks, lvl):
        self.put(s, [(lvl, x) for x in self._redim(toks)])

    def h_erase(self, s, toks, lvl):
        items = []
        for part in _split_top(toks[1:], (",",)):
            if part:
                items.append((lvl, "%s = [];" % self.E(self.parse(part), "lhs")))
        self.notes.append("Erase 改成了赋空数组；固定大小的数组在 VBA 里是清零，用到的话要改成重新 vbx.dim(...)")
        self.put(s, items)

    def h_general(self, s, toks, lvl):
        self.put(s, [(lvl, self._assign_or_call(toks, False))])

    def _debug(self, toks):
        if len(toks) < 3 or not _is_op(toks[1], ".") or toks[2].kind != "id":
            raise ConvertError("Debug 写法看不懂")
        m = toks[2].low
        rest = toks[3:]
        if m == "print":
            parts = [p for p in _split_top(rest, (";", ",")) if p]
            return "Debug.Print(%s);" % ", ".join(self.expr(p) for p in parts)
        if m == "assert":
            return "console.assert(%s);" % self.expr(rest)
        raise ConvertError("Debug.%s 不认识" % toks[2].val)

    def _redim(self, toks):
        rest = toks[1:]
        preserve = False
        if rest and _is_kw(rest[0], "preserve"):
            preserve, rest = True, rest[1:]
        out = []
        for d in parse_decl_parts(rest):
            if not d["bounds"]:
                raise ConvertError("ReDim 没写大小")
            nm = self._plain_var(d["name"])
            b = ", ".join(self._bound(lo, hi) for lo, hi in d["bounds"])
            if preserve:
                out.append("%s = vbx.redim(%s, true, %s);" % (nm, nm, b))
            else:
                out.append("%s = vbx.dim(%s);" % (nm, b))
        return out

    def _call_stmt(self, toks):
        node = self.parse(toks)
        if node.t != "call":
            node = N("call", node, [])
        return self._emit_call_stmt(node)

    def _emit_call_stmt(self, node):
        callee = node.a
        if callee.t == "mem" and callee.a.t == "id" and callee.a.a.lower() == "err" and self.lookup("err") is None:
            m = callee.b.lower()
            if m == "raise":
                args = [x for _, x in node.b]
                num = self.E(args[0]) if args and args[0] is not None else "0"
                desc = self.E(args[2]) if len(args) > 2 and args[2] is not None else '"错误 " + %s' % num
                return "throw new Error(%s);" % desc
            if m == "clear":
                return "// Err.Clear（JS 里不需要）"
        if callee.t in ("id", "mem") and not node.b:
            if callee.t == "id":
                low = callee.a.lower()
                if self.lookup(low) is not None and self.lookup(low).kind == "array":
                    raise ConvertError("数组不能当语句")
            if callee.t == "mem":
                return "%s.%s();" % (self.W(callee.a, "obj", P_CALL), callee.b)
        code, _ = self.e_call(node, "arg")
        return code + ";"

    def _assign_or_call(self, toks, is_set):
        j = chain_end(toks)
        if j == 0:
            raise ConvertError("语句开头看不懂")
        if j < len(toks) and _is_op(toks[j], "="):
            return self._assign(toks[:j], toks[j + 1:], is_set)
        if is_set:
            raise ConvertError("Set 语句缺等号")
        callee = self.parse(toks[:j])
        p = ExprParser(toks[j:], self.with_vars[-1] if self.with_vars else None)
        args = p.args_free()
        if callee.t == "call":
            if args:
                raise ConvertError("调用写法看不懂")
            node = callee
        else:
            node = N("call", callee, args)
        if node.b and node.a.t == "mem" and node.a.a.t == "id" and node.a.a.a.lower() == "debug":
            raise ConvertError("Debug 写法看不懂")
        return self._emit_call_stmt(node)

    def _assign(self, lt, rt, is_set):
        lhs = self.parse(lt)
        rhs = self.parse(rt)
        # 字典/集合：d(k) = v、d.Item(k) = v
        if lhs.t == "call":
            c = lhs.a
            tgt = None
            if c.t == "id" and (self.lookup(c.a.lower()) or Var("", "")).kind == "dict":
                tgt = js_ident(c.a)
            elif c.t == "mem" and c.b.lower() == "item" and c.a.t == "id" and \
                    (self.lookup(c.a.a.lower()) or Var("", "")).kind == "dict":
                tgt = js_ident(c.a.a)
            if tgt is not None:
                if len(lhs.b) != 1 or lhs.b[0][1] is None:
                    raise ConvertError("字典赋值写法看不懂")
                return "%s.setItem(%s, %s);" % (tgt, self.E(lhs.b[0][1]), self.E(rhs, "obj" if is_set else "value"))
        rctx = "obj" if is_set else "value"
        rc = self.E(rhs, rctx)
        if not is_set:
            lvar = self.lookup(lhs.a.lower()) if lhs.t == "id" else None
            if lhs.t == "id" and lvar is not None and lvar.kind in ("array", "variant") and \
                    self.multi_range(rhs, lvar.kind == "array"):
                rc = "vbx.from2D(%s)" % rc
                self.notes.append("一片单元格读进数组：用 vbx.from2D 补成从 1 开始的下标，请在 WPS 里实测返回结构")
            elif (lhs.t == "mem" and lhs.b.lower() in ("value", "value2") or self.rangeish(lhs)) and rhs.t == "id" \
                    and (self.lookup(rhs.a.lower()) or Var("", "")).kind == "array":
                rc = "vbx.to2D(%s)" % rc
        lc = self.E(lhs, "lhs")
        if lc.endswith(")") or lc.startswith("(") or lhs.t in ("num", "str", "bin", "un"):
            raise ConvertError("这种赋值写法 JS 里不支持")
        return "%s = %s;" % (lc, rc)


def project_procs(mods) -> dict:
    """所有模块里的过程名（小写 → 原名），用来区分“调用过程”和“数组下标”。"""
    res = {}
    for m in mods:
        for _ln, code, _c in logical_lines(m.code):
            mm = PROC_RE.match(mask_strings(code))
            if mm and not re.match(r"\s*((Public|Private)\s+)?Declare\b", code, re.I):
                nm = mm.group(5)
                if not CTRL_EVENT_RE.match(nm) and not DOC_EVENT_RE.match(nm):
                    res[nm.lower()] = nm
    return res


def convert_module(mod: Module, audit_res: dict, procs: dict) -> dict:
    cv = ModuleConverter(mod, audit_res, procs)
    body = cv.run()
    b = sum(1 for f in audit_res["findings"] if f.tier == BLOCKER)
    w = sum(1 for f in audit_res["findings"] if f.tier == REWRITE)
    head = ["// ===== vba2jsa %s 转出的 WPS JS 宏（JSA）草稿 =====" % __version__,
            "// 原模块：%s（%s），来自 %s" % (mod.name, KIND_CN.get(mod.kind, mod.kind),
                                        os.path.basename(mod.source.split("!")[0]) if mod.source else "（文本）"),
            "// 体检：一定跑不了 %d 处，需要改写 %d 处。本文件待办 %d 条；转不了的语句原样保留成注释，%d 处加了 throw，跑到那里会报错停下。"
            % (b, w, cv.n_todo, cv.n_throw),
            "// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。",
            "// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。"]
    if mod.kind == "form":
        head.append("// TODO: [跑不了] 这是 VBA 窗体（UserForm）模块。%s" % _USERFORM_ADVICE)
    elif mod.kind == "class":
        head.append("// TODO: [需改写] 这是类模块：下面按普通函数转出，要手工改写成 JS class。")
    elif mod.kind == "document":
        head.append("// TODO: [需改写] 这是工作表/工作簿模块：事件过程要在 WPS 里重新挂接，国产 Linux 版是否支持要实测。")
    head.append("")
    return {"module": mod.name, "kind": mod.kind, "js": "\n".join(head) + body, "todo": cv.n_todo + (1 if mod.kind != "standard" else 0),
            "throws": cv.n_throw, "blockers": b, "rewrites": w}


def convert(mods: list, rep: dict = None) -> list:
    if rep is None:
        rep = audit(mods)
    procs = project_procs(mods)
    return [convert_module(m, r, procs) for m, r in zip(mods, rep["modules"])]


# ===========================================================================
# 7. vbx.js：转出的草稿用到的 VBA 兼容函数（随 convert 一起输出）
# ===========================================================================

VBX_JS = r'''// vbx.js —— vba2jsa 生成的 WPS JS 宏草稿用到的 VBA 兼容函数（MIT License）
// 用法：在 WPS 的 JS 宏编辑器里新建一个模块，把本文件全部内容贴进去，和转出的模块放在同一个工程。
// 这些函数尽量照 VBA 的行为写（下标从 1 开始的 Mid/InStr、银行家舍入的 Round 等），但不保证完全一致，请实测。
var vbx = (function () {
  "use strict";
  var V = {};
  function isArr(a) { return Array.isArray(a); }
  function lb(a) { return (a && typeof a.__lb === "number") ? a.__lb : 0; }
  function setLb(a, lo) { Object.defineProperty(a, "__lb", { value: lo, writable: true, enumerable: false }); return a; }
  function str(v) { return (v === undefined || v === null) ? "" : String(v); }
  function num(v) {
    if (v === undefined || v === null || v === "") return 0;
    if (typeof v === "boolean") return v ? -1 : 0;
    if (v instanceof Date) return V.CDbl(v);
    var n = Number(v);
    if (isNaN(n)) throw new Error("类型不匹配：" + v);
    return n;
  }

  // ---- 数组：保留 VBA 的下标（Dim a(1 To 10) → 长度 11，a[1]..a[10]）----
  function mk(dims, k) {
    var lo = dims[k][0], hi = dims[k][1], a = new Array(hi + 1);
    for (var i = 0; i <= hi; i++) a[i] = (k + 1 < dims.length && i >= lo) ? mk(dims, k + 1) : undefined;
    return setLb(a, lo);
  }
  function norm(args) {
    return Array.prototype.map.call(args, function (d) { return isArr(d) ? [d[0], d[1]] : [0, d]; });
  }
  V.dim = function () { return mk(norm(arguments), 0); };
  V.redim = function (old, preserve) {
    var dims = norm(Array.prototype.slice.call(arguments, 2)), a = mk(dims, 0);
    if (preserve && isArr(old)) {
      (function cp(src, dst) {
        for (var i = lb(dst); i < dst.length && i < src.length; i++) {
          if (isArr(src[i]) && isArr(dst[i])) cp(src[i], dst[i]); else dst[i] = src[i];
        }
      })(old, a);
    }
    return a;
  };
  function dimAt(a, d) { var x = a; for (var k = 1; k < (d || 1); k++) x = x[lb(x)]; if (!isArr(x)) throw new Error("下标越界"); return x; }
  V.UBound = function (a, d) { return dimAt(a, d).length - 1; };
  V.LBound = function (a, d) { return lb(dimAt(a, d)); };
  // 一片单元格的值 → 从 1 开始的二维数组（和 VBA 的 Range.Value 一样用 a[行][列]）
  V.from2D = function (v) {
    if (!isArr(v)) return v;
    var rows = isArr(v[0]) ? v : [v], out = setLb([undefined], 1);
    for (var r = 0; r < rows.length; r++) out.push(setLb([undefined].concat(rows[r]), 1));
    return out;
  };
  // 从 1（或 0）开始的数组 → 写回单元格用的二维数组
  V.to2D = function (a) {
    if (!isArr(a)) return a;
    var rows = a.slice(lb(a));
    if (!rows.length || !isArr(rows[0])) return [rows];
    return rows.map(function (r) { return isArr(r) ? r.slice(lb(r)) : [r]; });
  };
  // For Each：数组（按 VBA 的顺序，二维按列）、集合、字典、WPS 对象集合都能用
  V.each = function (c) {
    if (c === undefined || c === null) return [];
    if (isArr(c)) {
      var body = c.slice(lb(c));
      if (body.length && isArr(body[0])) {
        var out = [], first = body[0], c0 = lb(first);
        for (var j = c0; j < first.length; j++) for (var i = 0; i < body.length; i++) out.push(body[i][j]);
        return out;
      }
      return body;
    }
    if (c instanceof Dictionary) return c.Keys();
    if (c instanceof Collection) return c._items.slice();
    if (typeof c.Count !== "undefined" && typeof c.Item === "function") {
      var n = typeof c.Count === "function" ? c.Count() : c.Count, res = [];
      for (var k = 1; k <= n; k++) res.push(c.Item(k));
      return res;
    }
    if (typeof c[Symbol.iterator] === "function") return Array.from(c);
    return [c];
  };

  // ---- 字符串（下标从 1 开始）----
  V.Len = function (s) { return str(s).length; };
  V.Left = function (s, n) { return str(s).substring(0, Math.max(0, n)); };
  V.Right = function (s, n) { s = str(s); return n <= 0 ? "" : s.substring(Math.max(0, s.length - n)); };
  V.Mid = function (s, start, n) { s = str(s); return n === undefined ? s.substring(start - 1) : s.substr(start - 1, Math.max(0, n)); };
  V.InStr = function (a, b, c, cmp) {
    var start = 1, s1 = a, s2 = b;
    if (typeof a === "number" && c !== undefined) { start = a; s1 = b; s2 = c; } else { cmp = c; }
    s1 = str(s1); s2 = str(s2);
    if (cmp === 1) { s1 = s1.toLowerCase(); s2 = s2.toLowerCase(); }
    if (start > s1.length && s2 !== "") return 0;
    return s1.indexOf(s2, start - 1) + 1;
  };
  V.InStrRev = function (s, f, start, cmp) {
    s = str(s); f = str(f);
    if (cmp === 1) { s = s.toLowerCase(); f = f.toLowerCase(); }
    var from = (start === undefined || start === -1) ? s.length : start - 1;
    return s.lastIndexOf(f, from) + 1;
  };
  V.Trim = function (s) { return str(s).replace(/^ +| +$/g, ""); };
  V.LTrim = function (s) { return str(s).replace(/^ +/, ""); };
  V.RTrim = function (s) { return str(s).replace(/ +$/, ""); };
  V.UCase = function (s) { return str(s).toUpperCase(); };
  V.LCase = function (s) { return str(s).toLowerCase(); };
  V.Replace = function (s, f, r, start, count, cmp) {
    s = str(s); f = str(f); r = str(r);
    if (start && start > 1) s = s.substring(start - 1);
    if (f === "") return s;
    var out = "", i = 0, done = 0, hay = cmp === 1 ? s.toLowerCase() : s, nd = cmp === 1 ? f.toLowerCase() : f;
    while (true) {
      var k = (count === undefined || count < 0 || done < count) ? hay.indexOf(nd, i) : -1;
      if (k < 0) { out += s.substring(i); break; }
      out += s.substring(i, k) + r; i = k + f.length; done++;
    }
    return out;
  };
  V.Split = function (s, d, limit) {
    s = str(s); if (s === "") return [];
    var parts = s.split(d === undefined ? " " : d);
    if (limit !== undefined && limit > 0 && parts.length > limit) parts = parts.slice(0, limit - 1).concat(parts.slice(limit - 1).join(d));
    return parts;
  };
  V.Join = function (a, d) { return (isArr(a) ? a.slice(lb(a)) : []).map(str).join(d === undefined ? " " : d); };
  V.StrComp = function (a, b, cmp) { a = str(a); b = str(b); if (cmp === 1) { a = a.toLowerCase(); b = b.toLowerCase(); } return a < b ? -1 : a > b ? 1 : 0; };
  V.StrReverse = function (s) { return str(s).split("").reverse().join(""); };
  V.Space = function (n) { return new Array(Math.max(0, n) + 1).join(" "); };
  V.String = function (n, ch) { ch = typeof ch === "number" ? String.fromCharCode(ch) : str(ch).charAt(0); return new Array(Math.max(0, n) + 1).join(ch); };
  V.Asc = function (s) { s = str(s); if (!s) throw new Error("Asc 的参数是空字符串"); return s.charCodeAt(0); };
  V.AscW = V.Asc;
  V.Hex = function (n) { return Math.round(num(n)).toString(16).toUpperCase(); };
  V.Oct = function (n) { return Math.round(num(n)).toString(8); };
  V.Filter = function (a, f, inc) { return a.slice(lb(a)).filter(function (x) { return (str(x).indexOf(f) >= 0) === (inc !== false); }); };
  V.MonthName = function (m) { return m + "月"; };

  // ---- 转换与判断 ----
  V.CStr = function (v) {
    if (v === undefined || v === null) return "";
    if (typeof v === "boolean") return v ? "True" : "False";
    if (typeof v === "number") return String(Number(v.toPrecision(15)));
    if (v instanceof Date) return V.Format(v, (v.getHours() || v.getMinutes() || v.getSeconds()) ? "yyyy/m/d h:nn:ss" : "yyyy/m/d");
    return String(v);
  };
  V.Round = function (x, d) {
    x = num(x); d = d || 0;
    var m = Math.pow(10, d), v = x * m, f = Math.floor(v), diff = v - f;
    var r = Math.abs(diff - 0.5) < 1e-9 ? (f % 2 === 0 ? f : f + 1) : Math.round(v);
    return r / m;
  };
  V.CLng = function (x) { return V.Round(num(x), 0); };
  V.CInt = V.CLng;
  V.CByte = V.CLng;
  V.CBool = function (x) { if (typeof x === "string") { var t = x.trim().toLowerCase(); if (t === "true") return true; if (t === "false") return false; } return num(x) !== 0; };
  V.CVar = function (x) { return x; };
  V.Nz = function (x, d) { return (x === null || x === undefined) ? (d === undefined ? "" : d) : x; };
  V.Val = function (s) {
    s = str(s).replace(/[ \t\r\n]/g, "");
    var m = /^&[hH]([0-9a-fA-F]+)/.exec(s); if (m) return parseInt(m[1], 16);
    m = /^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?/.exec(s);
    return m ? Number(m[0].replace(/[dD]/, "e")) : 0;
  };
  V.IsNumeric = function (v) {
    if (v === undefined || typeof v === "number" || typeof v === "boolean") return true;
    if (v === null || v instanceof Date) return false;
    var s = String(v).trim(); return s !== "" && !isNaN(Number(s.replace(/,/g, "")));
  };
  // 单元格的空值在 JSA 里可能是 undefined/null/空字符串，这里都当成“空”
  V.isBlank = function (v) { return v === undefined || v === null || v === ""; };
  V.IsEmpty = V.isBlank;
  V.IsNull = function (v) { return v === null; };
  V.IsObject = function (v) { return v !== null && typeof v === "object" && !isArr(v) && !(v instanceof Date); };
  V.TypeName = function (v) {
    if (v === undefined) return "Empty"; if (v === null) return "Null";
    if (typeof v === "string") return "String"; if (typeof v === "boolean") return "Boolean";
    if (typeof v === "number") return Number.isInteger(v) ? "Long" : "Double";
    if (v instanceof Date) return "Date"; if (isArr(v)) return "Variant()";
    return (v.constructor && v.constructor.name) || "Object";
  };
  V.Xor = function (a, b) { return Boolean(a) !== Boolean(b); };
  V.Eqv = function (a, b) { return Boolean(a) === Boolean(b); };
  V.Imp = function (a, b) { return !a || Boolean(b); };
  V.errNumber = function (e) { return (e && typeof e.number === "number") ? e.number : (e ? 1 : 0); };

  // ---- 日期（单元格里的日期可能是序号数字，也可能是 Date，按实测再调）----
  function toDate(d) {
    if (d instanceof Date) return d;
    if (typeof d === "number") {   // 日期序号：按本地时间的年月日时分秒来算，避开 1899 年的历史时区偏差
      var u = new Date(Date.UTC(1899, 11, 30) + Math.round(d * 86400000));
      return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds(), u.getUTCMilliseconds());
    }
    if (d === undefined || d === null || d === "") return new Date(1899, 11, 30);
    var s = String(d).trim().replace(/年|月/g, "/").replace(/日/g, "").replace(/-/g, "/");
    var t = new Date(s); if (isNaN(t.getTime())) throw new Error("不是日期：" + d); return t;
  }
  V.CDate = toDate;
  V.DateValue = function (d) { var t = toDate(d); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); };
  V.TimeValue = function (s) { var m = /(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(str(s)); if (!m) throw new Error("不是时间：" + s); return V.TimeSerial(+m[1], +m[2], +(m[3] || 0)); };
  V.CDbl = function (d) {
    if (typeof d === "number") return d;
    var t = toDate(d);
    return (Date.UTC(t.getFullYear(), t.getMonth(), t.getDate(), t.getHours(), t.getMinutes(), t.getSeconds(), t.getMilliseconds()) - Date.UTC(1899, 11, 30)) / 86400000;
  };
  // VBA 里日期 ± 数字 = 日期（单位是天），日期 - 日期 = 相差天数
  V.datePlus = function (a, b) { return toDate(V.CDbl(a) + V.CDbl(b)); };
  V.dateMinus = function (a, b) {
    if ((a instanceof Date) && (b instanceof Date)) return V.CDbl(a) - V.CDbl(b);
    return toDate(V.CDbl(a) - V.CDbl(b));
  };
  V.IsDate = function (v) { if (v instanceof Date) return true; if (typeof v !== "string" || !v.trim()) return false; try { toDate(v); return true; } catch (e) { return false; } };
  V.Date = function () { var n = new Date(); return new Date(n.getFullYear(), n.getMonth(), n.getDate()); };
  V.Time = function () { var n = new Date(); return V.TimeSerial(n.getHours(), n.getMinutes(), n.getSeconds()); };
  V.Timer = function () { var n = new Date(); return n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds() + n.getMilliseconds() / 1000; };
  V.Year = function (d) { return toDate(d).getFullYear(); };
  V.Month = function (d) { return toDate(d).getMonth() + 1; };
  V.Day = function (d) { return toDate(d).getDate(); };
  V.Hour = function (d) { return toDate(d).getHours(); };
  V.Minute = function (d) { return toDate(d).getMinutes(); };
  V.Second = function (d) { return toDate(d).getSeconds(); };
  V.Weekday = function (d, first) { first = first || 1; return ((toDate(d).getDay() + 1 - first + 7) % 7) + 1; };
  V.DateSerial = function (y, m, d) { return new Date(y, m - 1, d); };
  V.TimeSerial = function (h, m, s) { return toDate((h * 3600 + m * 60 + s) / 86400); };
  V.DateAdd = function (iv, n, d) {
    var t = new Date(toDate(d).getTime()); iv = String(iv).toLowerCase();
    if (iv === "yyyy" || iv === "q" || iv === "m") {
      // 月末对齐：1 月 31 日加一个月是 2 月最后一天（和 VBA 一样），不是 3 月初
      var add = iv === "yyyy" ? 12 * n : iv === "q" ? 3 * n : n, day = t.getDate();
      t.setDate(1); t.setMonth(t.getMonth() + add);
      t.setDate(Math.min(day, new Date(t.getFullYear(), t.getMonth() + 1, 0).getDate()));
    }
    else if (iv === "d" || iv === "y" || iv === "w") t.setDate(t.getDate() + n);
    else if (iv === "ww") t.setDate(t.getDate() + 7 * n);
    else if (iv === "h") t.setTime(t.getTime() + n * 3600000);
    else if (iv === "n") t.setTime(t.getTime() + n * 60000);
    else if (iv === "s") t.setTime(t.getTime() + n * 1000);
    else throw new Error("DateAdd 不认识的间隔：" + iv);
    return t;
  };
  V.DateDiff = function (iv, d1, d2) {
    var a = toDate(d1), b = toDate(d2); iv = String(iv).toLowerCase();
    var day = function (x) { return Date.UTC(x.getFullYear(), x.getMonth(), x.getDate()) / 86400000; };
    if (iv === "yyyy") return b.getFullYear() - a.getFullYear();
    if (iv === "q") return Math.floor(b.getMonth() / 3) - Math.floor(a.getMonth() / 3) + 4 * (b.getFullYear() - a.getFullYear());
    if (iv === "m") return (b.getFullYear() - a.getFullYear()) * 12 + b.getMonth() - a.getMonth();
    if (iv === "d" || iv === "y") return day(b) - day(a);
    if (iv === "w" || iv === "ww") return Math.trunc((day(b) - day(a)) / 7);
    var ms = b.getTime() - a.getTime();
    if (iv === "h") return Math.trunc(ms / 3600000);
    if (iv === "n") return Math.trunc(ms / 60000);
    if (iv === "s") return Math.trunc(ms / 1000);
    throw new Error("DateDiff 不认识的间隔：" + iv);
  };

  // ---- Format：只支持常见格式，其余照原样返回并提示 ----
  function pad(n, w) { n = String(n); while (n.length < w) n = "0" + n; return n; }
  function fmtDate(d, f) {
    var toks = [], i = 0, k;
    while (i < f.length) {
      var m = /^(yyyy|yy|mmmm|mmm|mm|m|dd|d|hh|h|nn|n|ss|s)/i.exec(f.substring(i));
      if (m) { toks.push({ t: m[1].toLowerCase() }); i += m[1].length; } else { toks.push({ lit: f.charAt(i) }); i++; }
    }
    // m/mm 紧跟在 h 后面、或后面紧接着 s 时，是“分钟”
    for (k = 0; k < toks.length; k++) {
      if (toks[k].t !== "m" && toks[k].t !== "mm") continue;
      var prev = null, next = null, p, q;
      for (p = k - 1; p >= 0; p--) if (toks[p].t) { prev = toks[p].t; break; }
      for (q = k + 1; q < toks.length; q++) if (toks[q].t) { next = toks[q].t; break; }
      if (prev === "h" || prev === "hh" || next === "s" || next === "ss") toks[k].t = toks[k].t === "m" ? "n" : "nn";
    }
    return toks.map(function (x) {
      switch (x.t) {
        case "yyyy": return String(d.getFullYear());
        case "yy": return pad(d.getFullYear() % 100, 2);
        case "mmmm": case "mmm": return (d.getMonth() + 1) + "月";
        case "mm": return pad(d.getMonth() + 1, 2);
        case "m": return String(d.getMonth() + 1);
        case "dd": return pad(d.getDate(), 2);
        case "d": return String(d.getDate());
        case "hh": return pad(d.getHours(), 2);
        case "h": return String(d.getHours());
        case "nn": return pad(d.getMinutes(), 2);
        case "n": return String(d.getMinutes());
        case "ss": return pad(d.getSeconds(), 2);
        case "s": return String(d.getSeconds());
        default: return x.lit;
      }
    }).join("");
  }
  function fmtNum(x, f) {
    var pct = f.indexOf("%") >= 0, body = f.replace(/[%"]/g, "");
    var dot = body.indexOf("."), dec = dot >= 0 ? body.substring(dot + 1).replace(/[^0#]/g, "").length : 0;
    if (pct) x = x * 100;
    var s = V.Round(x, dec).toFixed(dec);
    if (body.indexOf(",") >= 0) { var p = s.split("."); p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ","); s = p.join("."); }
    var optional = dot >= 0 ? body.substring(dot + 1).replace(/[^0#]/g, "") : "";
    if (optional.indexOf("#") >= 0 && s.indexOf(".") >= 0) { s = s.replace(/0+$/, ""); if (s.slice(-1) === ".") s = s.slice(0, -1); }
    return s + (pct ? "%" : "");
  }
  V.Format = function (v, f) {
    if (f === undefined || f === "") return V.CStr(v);
    var lf = String(f).toLowerCase();
    if (lf === "general number") return V.CStr(num(v));
    if (lf === "fixed") return fmtNum(num(v), "0.00");
    if (lf === "standard") return fmtNum(num(v), "#,##0.00");
    if (lf === "percent") return fmtNum(num(v), "0.00%");
    if (lf === "short date") return fmtDate(toDate(v), "yyyy/m/d");
    if (lf === "long date") return fmtDate(toDate(v), "yyyy年m月d日");
    if (lf === "@") return V.CStr(v);
    if (/[yd]|hh|nn|ss/i.test(f) && !/^[#0,.%]+$/.test(f)) return fmtDate(toDate(v), String(f));
    if (/^[#0,.%"]+$/.test(f)) return fmtNum(num(v), f);
    throw new Error("vbx.Format 不支持这个格式，请手工改写：" + f);
  };

  // ---- Like ----
  V.Like = function (s, p) {
    var re = "", i = 0; p = str(p);
    while (i < p.length) {
      var c = p.charAt(i);
      if (c === "*") re += "[\\s\\S]*";
      else if (c === "?") re += "[\\s\\S]";
      else if (c === "#") re += "\\d";
      else if (c === "[") {
        var j = p.indexOf("]", i); if (j < 0) throw new Error("Like 模式串缺 ]");
        var cls = p.substring(i + 1, j); if (cls.charAt(0) === "!") cls = "^" + cls.substring(1);
        re += "[" + cls.replace(/\\/g, "\\\\") + "]"; i = j;
      } else re += c.replace(/[.*+?^${}()|[\]\\\/]/g, "\\$&");
      i++;
    }
    return new RegExp("^" + re + "$").test(str(s));
  };

  // ---- Collection / Dictionary / RegExp ----
  function Collection() { this._items = []; this._keys = []; }
  Collection.prototype.Add = function (item, key, before, after) {
    var pos = this._items.length;
    if (before !== undefined) pos = this._index(before);
    else if (after !== undefined) pos = this._index(after) + 1;
    if (key !== undefined) { key = String(key).toLowerCase(); if (this._keys.indexOf(key) >= 0) throw new Error("集合里已经有这个关键字：" + key); }
    this._items.splice(pos, 0, item); this._keys.splice(pos, 0, key === undefined ? null : key);
  };
  Collection.prototype._index = function (k) {
    if (typeof k === "number") { if (k < 1 || k > this._items.length) throw new Error("下标越界"); return k - 1; }
    var i = this._keys.indexOf(String(k).toLowerCase()); if (i < 0) throw new Error("集合里没有这个关键字：" + k); return i;
  };
  Collection.prototype.Item = function (k) { return this._items[this._index(k)]; };
  Collection.prototype.Remove = function (k) { var i = this._index(k); this._items.splice(i, 1); this._keys.splice(i, 1); };
  Object.defineProperty(Collection.prototype, "Count", { get: function () { return this._items.length; } });

  function Dictionary() { this._m = new Map(); this.CompareMode = 0; }
  Dictionary.prototype._k = function (k) { return (this.CompareMode === 1 && typeof k === "string") ? k.toLowerCase() : k; };
  Dictionary.prototype.Add = function (k, v) {
    var kk = this._k(k); if (this._m.has(kk)) throw new Error("字典里已经有这个关键字：" + k); this._m.set(kk, [k, v]);
  };
  Dictionary.prototype.Exists = function (k) { return this._m.has(this._k(k)); };
  // VBA 里读一个不存在的键会自动加上这个键（值为空），这里照做
  Dictionary.prototype.Item = function (k) { var kk = this._k(k); if (!this._m.has(kk)) this._m.set(kk, [k, undefined]); return this._m.get(kk)[1]; };
  Dictionary.prototype.setItem = function (k, v) { var kk = this._k(k), old = this._m.get(kk); this._m.set(kk, [old ? old[0] : k, v]); };
  Dictionary.prototype.Remove = function (k) { var kk = this._k(k); if (!this._m.has(kk)) throw new Error("字典里没有这个关键字：" + k); this._m.delete(kk); };
  Dictionary.prototype.RemoveAll = function () { this._m.clear(); };
  Dictionary.prototype.Keys = function () { return Array.from(this._m.values()).map(function (p) { return p[0]; }); };
  Dictionary.prototype.Items = function () { return Array.from(this._m.values()).map(function (p) { return p[1]; }); };
  Object.defineProperty(Dictionary.prototype, "Count", { get: function () { return this._m.size; } });

  function RegExpV() { this.Pattern = ""; this.Global = false; this.IgnoreCase = false; this.MultiLine = false; }
  RegExpV.prototype._re = function (g) { return new RegExp(this.Pattern, (g ? "g" : "") + (this.IgnoreCase ? "i" : "") + (this.MultiLine ? "m" : "")); };
  RegExpV.prototype.Test = function (s) { return this._re(false).test(str(s)); };
  RegExpV.prototype.Replace = function (s, r) { return str(s).replace(this._re(this.Global), str(r)); };
  RegExpV.prototype.Execute = function (s) {
    s = str(s); var re = this._re(true), out = [], m;
    while ((m = re.exec(s)) !== null) {
      out.push(match(m)); if (m[0] === "") re.lastIndex++; if (!this.Global) break;
    }
    out.Item = function (i) { return out[i]; };
    Object.defineProperty(out, "Count", { get: function () { return out.length; } });
    return out;
  };
  function match(m) {
    var subs = m.slice(1);
    var sm = function (i) { return subs[i]; };
    sm.Count = subs.length;
    return { Value: function () { return m[0]; }, FirstIndex: m.index, Length: m[0].length, SubMatches: sm,
             toString: function () { return m[0]; } };
  }
  V.Collection = Collection;
  V.Dictionary = Dictionary;
  V.RegExp = RegExpV;
  return V;
})();
'''


# ===========================================================================
# 8. 命令行
# ===========================================================================

def _safe_name(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("._") or "module"


def _out(text: str):
    try:
        sys.stdout.write(text)
    except UnicodeEncodeError:
        sys.stdout.buffer.write(text.encode("utf-8", "replace"))


def cmd_extract(args) -> int:
    mods = collect_modules(args.files)
    if args.list:
        for m in mods:
            _out("%s\t%s\t%d 行\t%s\n" % (m.name, KIND_CN.get(m.kind, m.kind), len(m.code.split("\n")), m.source))
        return 0
    if not args.out:
        for m in mods:
            _out("'===== %s（%s）=====\n%s\n" % (m.name, KIND_CN.get(m.kind, m.kind), m.code.rstrip()))
        return 0
    os.makedirs(args.out, exist_ok=True)
    used = set()
    for m in mods:
        fn = _safe_name(m.name) + m.ext
        if fn.lower() in used:
            fn = _safe_name(os.path.splitext(os.path.basename(m.source.split("!")[0]))[0]) + "_" + fn
        used.add(fn.lower())
        with open(os.path.join(args.out, fn), "w", encoding="utf-8", newline="\r\n") as f:
            f.write(m.code)
        _out("已导出 %s\n" % os.path.join(args.out, fn))
    return 0


def cmd_audit(args) -> int:
    mods = collect_modules(args.files)
    rep = audit(mods)
    text = render_json(rep) if args.format == "json" else render_markdown(rep)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        _out("体检报告已写到 %s（%s）\n" % (args.out, rep["verdict"]))
    else:
        _out(text + "\n")
    return 2 if args.fail_on_blocker and rep["blockers"] else 0


def cmd_convert(args) -> int:
    mods = collect_modules(args.files)
    rep = audit(mods)
    res = convert(mods, rep)
    os.makedirs(args.out, exist_ok=True)
    used = set()
    for r, m in zip(res, mods):
        fn = _safe_name(r["module"]) + ".js"
        if fn.lower() in used:
            fn = _safe_name(os.path.splitext(os.path.basename(m.source.split("!")[0]))[0]) + "_" + fn
        used.add(fn.lower())
        with open(os.path.join(args.out, fn), "w", encoding="utf-8") as f:
            f.write(r["js"])
        _out("%-28s 跑不了 %3d  需改写 %3d  TODO %3d  throw %3d\n" % (fn, r["blockers"], r["rewrites"], r["todo"], r["throws"]))
    with open(os.path.join(args.out, "vbx.js"), "w", encoding="utf-8") as f:
        f.write(VBX_JS)
    with open(os.path.join(args.out, "体检报告.md"), "w", encoding="utf-8") as f:
        f.write(render_markdown(rep))
    _out("输出目录：%s（另有 vbx.js 兼容函数和 体检报告.md）\n总评：%s\n" % (args.out, rep["verdict"]))
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="vba2jsa",
        description="单位换了国产系统（麒麟/统信 + WPS），Excel 宏全挂了？先体检，再转成 WPS JS 宏（JSA）草稿。")
    ap.add_argument("--version", action="version", version="vba2jsa " + __version__)
    sub = ap.add_subparsers(dest="cmd")
    p = sub.add_parser("extract", help="从 .xlsm/.xlsb/.xls/.docm 等文件里取出 VBA 源码")
    p.add_argument("files", nargs="+", help="宏文件或目录（也接受 .bas/.cls/.frm）")
    p.add_argument("-o", "--out", help="导出到这个目录（每个模块一个 .bas/.cls/.frm），不给就打印到屏幕")
    p.add_argument("--list", action="store_true", help="只列模块清单")
    p = sub.add_parser("audit", help="逐模块体检：国产 Linux WPS 上一定跑不了 / 需要改写 / 可以机械转换")
    p.add_argument("files", nargs="+")
    p.add_argument("--format", choices=("md", "json"), default="md")
    p.add_argument("-o", "--out", help="报告写到文件")
    p.add_argument("--fail-on-blocker", action="store_true", help="有“一定跑不了”的项时退出码为 2（方便批量筛文件）")
    p = sub.add_parser("convert", help="转成 WPS JS 宏（JSA）草稿，转不了的原样保留并标 TODO")
    p.add_argument("files", nargs="+")
    p.add_argument("-o", "--out", default="jsa_out", help="输出目录（默认 jsa_out）")
    args = ap.parse_args(argv)
    if not args.cmd:
        ap.print_help()
        return 1
    try:
        return {"extract": cmd_extract, "audit": cmd_audit, "convert": cmd_convert}[args.cmd](args)
    except VbaError as e:
        sys.stderr.write("出错：%s\n" % e)
        return 1
    except OSError as e:
        sys.stderr.write("读写文件出错：%s\n" % e)
        return 1


if __name__ == "__main__":
    sys.exit(main())
