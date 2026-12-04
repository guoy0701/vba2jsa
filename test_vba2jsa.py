# -*- coding: utf-8 -*-
"""vba2jsa 的离线测试：python -m unittest test_vba2jsa -v

不联网、不需要 Excel/WPS。用到 Node 的测试（检查转出的 JS 语法、真跑纯计算函数）在本机没有 node 时自动跳过。
测试用的 .xlsm/.xls/.docm 是用下面的 build_cfb / build_vba_streams 现造的（只为测试 extract，Excel 不一定能打开）。
"""
import io
import json
import math
import os
import random
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import vba2jsa as V  # noqa: E402

MACROS = os.path.join(HERE, "examples", "macros")
NODE = shutil.which("node")


def run_cli(args):
    """跑命令行，屏幕输出收起来不打印。"""
    with redirect_stdout(io.StringIO()):
        return V.main(args)


# ---------------------------------------------------------------------------
# 造测试文件：最小 OLE 复合文档 + VBA 工程
# ---------------------------------------------------------------------------

def build_cfb(streams: dict) -> bytes:
    """{"VBA/dir": bytes, ...} → OLE 复合文档（v3，512 字节扇区，小于 4096 字节的流放进小流）。"""
    SS, MS, CUT = 512, 64, 4096
    FREE, END, FATSECT, NOS = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    root = {"name": "Root Entry", "type": 5, "kids": {}, "data": None}
    for path, data in streams.items():
        node = root
        parts = path.split("/")
        for p in parts[:-1]:
            node = node["kids"].setdefault(p, {"name": p, "type": 1, "kids": {}, "data": None})
        node["kids"][parts[-1]] = {"name": parts[-1], "type": 2, "kids": {}, "data": data}
    entries, queue = [], [root]
    while queue:
        e = queue.pop(0)
        e["sid"] = len(entries)
        entries.append(e)
        queue.extend(sorted(e["kids"].values(), key=lambda x: (len(x["name"]), x["name"].upper())))
    for e in entries:
        kids = sorted(e["kids"].values(), key=lambda x: (len(x["name"]), x["name"].upper()))
        e["child"] = kids[0]["sid"] if kids else NOS
        for a, b in zip(kids, kids[1:]):
            a["right"] = b["sid"]
    mini, minifat, big = bytearray(), [], []
    for e in entries:
        if e["type"] != 2:
            continue
        d = e["data"]
        if len(d) < CUT:
            n = (len(d) + MS - 1) // MS
            e["start"] = len(mini) // MS if n else END
            for k in range(n):
                minifat.append(e["start"] + k + 1 if k < n - 1 else END)
            mini += d + b"\0" * (n * MS - len(d))
        else:
            big.append(e)
    n_dir = (len(entries) * 128 + SS - 1) // SS
    n_mf = (len(minifat) * 4 + SS - 1) // SS
    n_ms = (len(mini) + SS - 1) // SS
    n_big = sum((len(e["data"]) + SS - 1) // SS for e in big)
    D = n_dir + n_mf + n_ms + n_big
    F = 1
    while F * (SS // 4) < D + F:
        F += 1
    assert F <= 109
    fat = [FREE] * (F * SS // 4)
    for k in range(F):
        fat[k] = FATSECT
    pos = F

    def chain(n):
        nonlocal pos
        start = pos
        for k in range(n):
            fat[start + k] = start + k + 1 if k < n - 1 else END
        pos += n
        return start if n else END
    first_dir = chain(n_dir)
    first_mf = chain(n_mf)
    ms_start = chain(n_ms)
    for e in big:
        e["start"] = chain((len(e["data"]) + SS - 1) // SS)
    root["start"], root["data"] = ms_start, bytes(mini)
    dirb = bytearray()
    for e in entries:
        nm = e["name"].encode("utf-16-le")
        rec = bytearray(128)
        rec[:len(nm)] = nm
        struct.pack_into("<HBB", rec, 64, len(nm) + 2, e["type"], 1)
        struct.pack_into("<III", rec, 68, NOS, e.get("right", NOS), e["child"])
        size = len(e["data"]) if e["data"] is not None else 0
        start = e.get("start", END) if e["type"] != 1 else 0
        struct.pack_into("<IQ", rec, 116, start, size)
        dirb += rec
    while len(dirb) % SS:
        empty = bytearray(128)
        struct.pack_into("<III", empty, 68, NOS, NOS, NOS)
        dirb += empty
    mfb = b"".join(struct.pack("<I", x) for x in minifat)
    mfb += b"\xff" * ((-len(mfb)) % SS)
    body = b"".join(struct.pack("<%dI" % (SS // 4), *fat[i * 128:(i + 1) * 128]) for i in range(F))
    body += bytes(dirb) + mfb + bytes(mini) + b"\0" * ((-len(mini)) % SS)
    for e in big:
        body += e["data"] + b"\0" * ((-len(e["data"])) % SS)
    hdr = bytearray(512)
    hdr[:8] = V.CFB_MAGIC
    struct.pack_into("<HHHHH", hdr, 0x18, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIIII", hdr, 0x28, 0, F, first_dir, 0, CUT, first_mf if n_mf else END, n_mf, END, 0)
    difat = list(range(F)) + [FREE] * (109 - F)
    struct.pack_into("<109I", hdr, 0x4C, *difat)
    return bytes(hdr) + body


def build_vba_streams(modules, codepage=936, prefix=""):
    """modules: [(名字, kind, 源码)] → VBA 工程的几个流（dir 流按 MS-OVBA 的记录格式写）。"""
    enc = V._codepage_name(codepage)

    def rec(rid, data):
        return struct.pack("<HI", rid, len(data)) + data
    d = bytearray()
    d += rec(0x0001, struct.pack("<I", 1)) + rec(0x0002, struct.pack("<I", 0x0804))
    d += rec(0x0014, struct.pack("<I", 0x0804)) + rec(0x0003, struct.pack("<H", codepage))
    d += rec(0x0004, b"VBAProject") + rec(0x0005, b"") + rec(0x0040, b"")
    d += rec(0x0006, b"") + rec(0x003D, b"") + rec(0x0007, struct.pack("<I", 0)) + rec(0x0008, struct.pack("<I", 0))
    d += struct.pack("<HI", 0x0009, 4) + struct.pack("<IH", 1, 0)
    d += rec(0x000C, b"") + rec(0x003C, b"")
    d += rec(0x000F, struct.pack("<H", len(modules))) + rec(0x0013, struct.pack("<H", 0xFFFF))
    streams, proj = {}, ['ID="{00000000-0000-0000-0000-000000000000}"']
    for name, kind, code in modules:
        nb, nu = name.encode(enc), name.encode("utf-16-le")
        cache = bytes(random.Random(name).randrange(256) for _ in range(53))  # 假的 performance cache
        d += rec(0x0019, nb) + rec(0x0047, nu) + rec(0x001A, nb) + rec(0x0032, nu)
        d += rec(0x001C, b"") + rec(0x0048, b"") + rec(0x0031, struct.pack("<I", len(cache)))
        d += rec(0x001E, struct.pack("<I", 0)) + rec(0x002C, struct.pack("<H", 0xFFFF))
        d += rec(0x0021 if kind == "standard" else 0x0022, b"") + rec(0x002B, b"")
        src = code.replace("\r\n", "\n").replace("\n", "\r\n").encode(enc, "replace")
        streams[prefix + "VBA/" + name] = cache + V.ovba_compress(src)
        proj.append({"standard": "Module=%s", "class": "Class=%s", "form": "BaseClass=%s",
                     "document": "Document=%s/&H00000000"}[kind] % name)
    d += struct.pack("<HI", 0x0010, 0)
    streams[prefix + "VBA/dir"] = V.ovba_compress(bytes(d))
    streams[prefix + "VBA/_VBA_PROJECT"] = b"\xcc\x61\xff\xff\x00\x00\x00"
    streams[prefix + "PROJECT"] = ("\r\n".join(proj) + "\r\n").encode(enc)
    return streams


def build_ooxml(vba_bin: bytes, part="xl/vbaProject.bin") -> bytes:
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr(part, vba_bin)
    return bio.getvalue()


def sample_modules():
    """examples/macros 里的样例 → [(名字, kind, 去掉导出头的源码)]"""
    res = []
    for fn in sorted(os.listdir(MACROS)):
        m = V.module_from_text(os.path.join(MACROS, fn))
        lines = m.code.split("\n")
        start = V._strip_designer(lines)
        res.append((m.name, m.kind, "\n".join(lines[start:])))
    return res


def body_lines(code):
    return [l.rstrip() for l in code.replace("\r\n", "\n").split("\n") if l.strip() and not l.startswith("Attribute VB_")]


# ---------------------------------------------------------------------------

class TestOvba(unittest.TestCase):
    def test_roundtrip(self):
        rnd = random.Random(7)
        cases = [b"", b"a", b"abcabcabcabc" * 3, bytes(rnd.randrange(256) for _ in range(9000)),
                 ("Sub 测试()\r\n    MsgBox \"你好\"\r\nEnd Sub\r\n" * 300).encode("gbk"), b"\0" * 4096, b"x" * 4097]
        for c in cases:
            self.assertEqual(V.ovba_decompress(V.ovba_compress(c)), c)

    def test_uncompressed_chunk(self):
        raw = bytes(range(256)) * 16          # 正好 4096 字节，存成不压缩块
        data = b"\x01" + struct.pack("<H", 0x3FFF) + raw
        self.assertEqual(V.ovba_decompress(data), raw)

    def test_bad_signature(self):
        with self.assertRaises(V.VbaError):
            V.ovba_decompress(b"\x02abc")


class TestExtract(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.mods = sample_modules()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _write(self, name, data):
        p = os.path.join(self.tmp, name)
        with open(p, "wb") as f:
            f.write(data)
        return p

    def _check(self, got, expect):
        self.assertEqual([m.name for m in got], [e[0] for e in expect])
        for m, (name, kind, code) in zip(got, expect):
            self.assertEqual(m.kind, kind, name)
            self.assertEqual(body_lines(m.code), body_lines(code), name)

    def test_xlsm(self):
        p = self._write("样例.xlsm", build_ooxml(build_cfb(build_vba_streams(self.mods))))
        self._check(V.extract(p), self.mods)

    def test_xls_ole(self):
        streams = build_vba_streams(self.mods[:4], prefix="_VBA_PROJECT_CUR/")
        streams["Workbook"] = b"\x09\x08" + b"\0" * 5000      # 假的工作簿流（大流，走普通扇区）
        p = self._write("老文件.xls", build_cfb(streams))
        self._check(V.extract(p), self.mods[:4])

    def test_docm_and_big_module(self):
        big = ("Attribute VB_Name = \"大模块\"\nSub 很长()\n" + "    x = x + 1 ' 注释注释注释\n" * 900 + "End Sub\n")
        mods = [("大模块", "standard", big)]
        p = self._write("文档.docm", build_ooxml(build_cfb(build_vba_streams(mods)), "word/vbaProject.bin"))
        got = V.extract(p)
        self.assertEqual(len(got), 1)
        self.assertEqual(body_lines(got[0].code), body_lines(big))

    def test_codepage_utf8_project(self):
        mods = [("Module1", "standard", "Sub A()\n    MsgBox \"中文 UTF-8\"\nEnd Sub\n")]
        p = self._write("u.xlsm", build_ooxml(build_cfb(build_vba_streams(mods, codepage=65001))))
        self.assertIn("中文 UTF-8", V.extract(p)[0].code)

    def test_no_macro(self):
        bio = io.BytesIO()
        with zipfile.ZipFile(bio, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
        p = self._write("无宏.xlsx", bio.getvalue())
        with self.assertRaises(V.VbaError):
            V.extract(p)
        with self.assertRaises(V.VbaError):
            V.extract(self._write("坏.xls", b"\xd0\xcf\x11\xe0" + b"\0" * 100))

    def test_text_files_gbk(self):
        p = os.path.join(self.tmp, "导出.bas")
        with open(p, "wb") as f:
            f.write("Attribute VB_Name = \"国标\"\r\nSub 你好()\r\nEnd Sub\r\n".encode("gbk"))
        m = V.extract(p)[0]
        self.assertEqual((m.name, m.kind), ("国标", "standard"))
        self.assertEqual([m.kind for m in V.collect_modules([MACROS]) if m.name in ("录入窗体", "Sheet1")],
                         ["form", "document"])

    def test_dir_skips_files_without_macros(self):
        d = tempfile.mkdtemp()
        try:
            with open(os.path.join(d, "a.xlsm"), "wb") as f:
                f.write(build_ooxml(build_cfb(build_vba_streams([("M1", "standard", "Sub A()\nEnd Sub\n")]))))
            with open(os.path.join(d, "无宏.xlsm"), "wb") as f:
                f.write(build_ooxml(b"", part="xl/workbook.xml"))
            with open(os.path.join(d, "坏的.xls"), "wb") as f:
                f.write(b"not an ole file")
            err = io.StringIO()
            old, sys.stderr = sys.stderr, err
            try:
                mods = V.collect_modules([d])
            finally:
                sys.stderr = old
            self.assertEqual([m.name for m in mods], ["M1"])
            self.assertEqual(err.getvalue().count("跳过"), 2)
            with self.assertRaises(V.VbaError):       # 直接点名的文件出错仍然报错
                V.collect_modules([os.path.join(d, "坏的.xls")])
        finally:
            shutil.rmtree(d)

    def test_cli_extract(self):
        p = self._write("样例.xlsm", build_ooxml(build_cfb(build_vba_streams(self.mods[:3]))))
        out = os.path.join(self.tmp, "src")
        self.assertEqual(run_cli(["extract", p, "-o", out]), 0)
        self.assertEqual(sorted(os.listdir(out)), sorted(n + ".bas" for n, _, _ in self.mods[:3]))


class TestAudit(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mods = V.collect_modules([MACROS])
        cls.rep = V.audit(cls.mods)
        cls.by = {r["module"]: r for r in cls.rep["modules"]}

    def rules(self, name, tier=None):
        return {f.rule for f in self.by[name]["findings"] if tier is None or f.tier == tier}

    def lines(self, name, rule):
        return sorted(f.line for f in self.by[name]["findings"] if f.rule == rule)

    def test_pure_calc_has_no_blocker(self):
        for name in ("水力计算", "个税计算", "报表汇总"):
            self.assertEqual(self.rules(name, V.BLOCKER), set(), name)

    def test_blockers(self):
        self.assertTrue({"dir", "createobject"} <= self.rules("文件夹遍历", V.BLOCKER))
        self.assertEqual(self.lines("文件夹遍历", "dir"), [12, 18])
        self.assertIn("createobject", self.rules("ADO查询", V.BLOCKER))
        self.assertTrue({"fileio", "shell", "fs", "createobject"} <= self.rules("导出文本", V.BLOCKER))
        self.assertTrue({"api", "ontime", "sendkeys", "registry", "environ"} <= self.rules("定时与API", V.BLOCKER))
        self.assertIn("userform", self.rules("录入窗体", V.BLOCKER))
        self.assertIn("activex", self.rules("录入窗体", V.BLOCKER))
        self.assertIn("userform", self.rules("字典去重", V.BLOCKER))   # 录入窗体.Show
        self.assertIn("activex", self.rules("Sheet1", V.BLOCKER))

    def test_rewrites(self):
        self.assertTrue({"onerror", "err", "collection"} <= self.rules("字典去重", V.REWRITE))
        self.assertTrue({"onerror", "goto", "like"} <= self.rules("清单校验", V.REWRITE))
        self.assertIn("with", self.rules("批量填表", V.REWRITE))
        self.assertIn("valuedefault", self.rules("报表汇总", V.REWRITE))
        self.assertIn("events", self.rules("Sheet1", V.REWRITE))
        self.assertIn("condcomp", self.rules("定时与API", V.REWRITE))
        self.assertIn("winpath", self.rules("文件夹遍历", V.REWRITE))
        # ThisWorkbook.Path & "\文件名" 这种拼路径也要报；正则里的 "\d+" 不能误报
        self.assertIn(27, self.lines("批量填表", "winpath"))
        self.assertNotIn(13, self.lines("清单校验", "winpath"))

    def test_each_finding_has_line_and_advice(self):
        for r in self.rep["modules"]:
            for f in r["findings"]:
                self.assertGreater(f.line, 0)
                self.assertTrue(f.advice)

    def test_reports(self):
        md = V.render_markdown(self.rep)
        self.assertIn("国产 Linux WPS 上一定跑不了", md)
        self.assertIn("| 文件夹遍历 |", md)
        data = json.loads(V.render_json(self.rep))
        self.assertEqual(len(data["modules"]), 13)
        self.assertTrue(data["verdict"].startswith("红"))

    def test_cli_fail_on_blocker(self):
        out = os.path.join(tempfile.mkdtemp(), "r.json")
        self.assertEqual(run_cli(["audit", os.path.join(MACROS, "07_导出文本.bas"), "--fail-on-blocker",
                                 "--format", "json", "-o", out]), 2)
        self.assertEqual(run_cli(["audit", os.path.join(MACROS, "11_个税计算.bas"), "--fail-on-blocker",
                                 "-o", out]), 0)


class TestConvert(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mods = V.collect_modules([MACROS])
        cls.res = {r["module"]: r for r in V.convert(cls.mods)}

    def js(self, name):
        return self.res[name]["js"]

    def conv(self, code, name="M"):
        mods = [V.Module(name, "standard", code)]
        return V.convert(mods)[0]["js"]

    def test_mechanical_basics(self):
        js = self.js("水力计算")
        self.assertIn("function 曼宁流量(断面, b, h, m, n, i) {", js)
        self.assertIn("function 过水面积(断面, b, h, m = 0) {", js)
        self.assertIn("const G = 9.81;", js)
        self.assertIn("Math.pow(R, (2 / 3))", js)
        self.assertIn("Math.sqrt(i)", js)
        self.assertNotIn("TODO:", js)
        js = self.js("报表汇总")
        self.assertIn("for (ws of vbx.each(ThisWorkbook.Worksheets)) {", js)
        self.assertIn('dst.Cells.Item(r, 1).Value2 = ws.Name;', js)       # 省略的 .Value 补上
        self.assertIn('"汇总完成，共 " + (r - 2) + " 个分表"', js)          # & → +
        self.assertIn("jsInformation", js)

    def test_value_read_write(self):
        js = self.conv('Sub A()\n    Range("A1").Value = Range("B1").Value + 1\n    x = Cells(2, 3)\nEnd Sub\n')
        self.assertIn('Range("A1").Value2 = Range("B1").Value() + 1;', js)
        self.assertIn("x = Cells.Item(2, 3).Value();", js)
        self.assertIn("let x;", js)                                       # 没 Dim 的变量补声明

    def test_control_flow(self):
        code = ("Sub A()\n    Dim i As Long, s As String\n    For i = 10 To 1 Step -2\n        If i Mod 3 = 0 Then\n"
                "            s = s & i\n        ElseIf i = 4 Then\n            Exit For\n        Else\n            s = s & \"-\"\n"
                "        End If\n    Next\n    Do Until Len(s) > 20\n        s = s & \"x\"\n    Loop\n    Do\n        i = i + 1\n"
                "    Loop While i < 5\n    While i > 0: i = i - 1: Wend\nEnd Sub\n")
        js = self.conv(code)
        self.assertIn("for (i = 10; i >= 1; i -= 2) {", js)
        self.assertIn("if (i % 3 == 0) {", js)
        self.assertIn("} else if (i == 4) {", js)
        self.assertIn("break;", js)
        self.assertIn("while (!(vbx.Len(s) > 20)) {", js)
        self.assertIn("} while (i < 5);", js)

    def test_select_case_forms(self):
        js = self.conv('Function F(x)\n    Select Case x\n        Case 1, 2: F = "a"\n        Case 3 To 5: F = "b"\n'
                       '        Case Is > 10: F = "c"\n        Case Else: F = "d"\n    End Select\nEnd Function\n')
        self.assertIn("if (__s1 == 1 || __s1 == 2) {", js)
        self.assertIn("} else if (__s1 >= 3 && __s1 <= 5) {", js)
        self.assertIn("} else if (__s1 > 10) {", js)
        self.assertIn("return __ret;", js)

    def test_with_and_arrays(self):
        js = self.js("批量填表")
        self.assertIn("let __w1 = tpl;  // With", js)
        self.assertIn('__w1.Range("B2").Value2 = data[i][1];', js)
        self.assertIn("outArr = vbx.dim([1, n], [1, 2]);", js)
        self.assertIn("data = vbx.from2D(", js)
        self.assertIn(".Resize(n, 2).Value2 = vbx.to2D(outArr);", js)
        self.assertIn("/*SaveChanges*/ false", js)

    def test_dictionary_and_try_catch(self):
        js = self.js("字典去重")
        self.assertIn("d = new vbx.Dictionary();", js)
        self.assertIn("d.setItem(data[i][1], d.Item(data[i][1]) + data[i][2]);", js)
        self.assertIn("try {", js)
        self.assertIn("} catch (__err) {", js)
        self.assertIn("__err.message", js)
        self.assertIn("let names = new vbx.Collection();", js)

    def test_goto_continue(self):
        js = self.js("清单校验")
        self.assertIn("continue;", js)
        self.assertIn('vbx.Like(code, "[A-Z][A-Z]-####")', js)
        self.assertIn("re = new vbx.RegExp();", js)

    def test_blockers_kept_as_todo_and_throw(self):
        js = self.js("文件夹遍历")
        self.assertIn("// TODO: [跑不了] 第12行 Dir", js)
        self.assertIn('// 原 VBA：f = Dir(folder & "*.xls*")', js)
        self.assertIn('throw new Error("vba2jsa：原第12行', js)
        js = self.js("导出文本")
        self.assertIn("// 原 VBA：Open path For Output As #fn", js)
        self.assertIn("// 原 VBA：Shell", js)
        self.assertNotIn("\nShell(", js)
        js = self.js("定时与API")
        self.assertIn("// 原 VBA：Private Declare PtrSafe Sub Sleep", js)
        self.assertIn("vbx.datePlus(new Date(), vbx.TimeValue(\"00:10:00\"))", js)
        js = self.js("录入窗体")
        self.assertIn("这是 VBA 窗体（UserForm）模块", js)
        self.assertIn("// 原 VBA：Unload Me", js)

    def test_every_todo_is_counted_and_nothing_silent(self):
        for name, r in self.res.items():
            self.assertEqual(r["js"].count("TODO:"), r["todo"], name)
            if r["blockers"]:
                self.assertIn("[跑不了]", r["js"], name)

    def test_unknown_statement_kept(self):
        js = self.conv("Sub A()\n    x = AddressOf Foo\n    Mid(s, 1, 1) = \"x\"\nEnd Sub\n")
        self.assertEqual(js.count("throw new Error"), 2)
        self.assertIn("// 原 VBA：x = AddressOf Foo", js)

    def test_odd_syntax_sample(self):
        js = self.js("杂项写法")
        self.assertNotIn("转换器处理这一句时出错", js)          # 没有内部错误
        self.assertIn("a[5] = 0xFF + 1.5E+3 - 0o17;", js)
        self.assertIn("function 判断(v, 严格 = false) {", js)
        self.assertIn("if (v < 下限) {", js)                      # Select Case True
        self.assertIn("let t = {};", js)                          # 自定义 Type 变量
        self.assertIn("const 预警 = 正常 + 1;", js)               # Enum
        self.assertIn("function 合计(...xs) {", js)               # ParamArray
        self.assertIn('throw new Error("自定义错误");', js)       # Err.Raise
        self.assertIn("d = vbx.datePlus(vbx.CDate(\"1/15/2026\"), 30);", js)
        self.assertIn("// 原 VBA：GoSub 子程序", js)

    def test_cli_convert(self):
        out = tempfile.mkdtemp()
        try:
            self.assertEqual(run_cli(["convert", MACROS, "-o", out]), 0)
            files = os.listdir(out)
            self.assertIn("vbx.js", files)
            self.assertIn("体检报告.md", files)
            self.assertEqual(len([f for f in files if f.endswith(".js")]), 14)
        finally:
            shutil.rmtree(out, ignore_errors=True)


@unittest.skipIf(NODE is None, "本机没有 node，跳过 JS 语法检查和真跑测试")
class TestWithNode(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.out = tempfile.mkdtemp()
        run_cli(["convert", MACROS, "-o", cls.out])

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.out, ignore_errors=True)

    def node(self, script):
        p = os.path.join(self.out, "_run.js")
        with open(p, "w", encoding="utf-8") as f:
            f.write(script)
        r = subprocess.run([NODE, p], capture_output=True, text=True, encoding="utf-8", timeout=60)
        self.assertEqual(r.returncode, 0, r.stderr)
        return r.stdout

    def load(self, *names):
        parts = []
        for n in ("vbx",) + names:
            with open(os.path.join(self.out, n + ".js"), encoding="utf-8") as f:
                parts.append(f.read())
        return "\n".join(parts)

    def test_syntax_all(self):
        for fn in sorted(os.listdir(self.out)):
            if fn.endswith(".js") and not fn.startswith("_"):
                r = subprocess.run([NODE, "--check", os.path.join(self.out, fn)], capture_output=True, text=True,
                                   encoding="utf-8")
                self.assertEqual(r.returncode, 0, fn + "\n" + r.stderr)

    def test_hydraulics_numbers(self):
        out = self.node(self.load("水力计算") + """
console.log(JSON.stringify([曼宁流量("梯形", 2, 1, 1.5, 0.025, 0.001), 正常水深("矩形", 3, 0, 0.014, 0.0005, 5),
  弗劳德数(5, 3, 3), 过水面积("三角形", 0, 2, 1.5)]));""")
        q, h, fr, a = json.loads(out)
        A, P = (2 + 1.5) * 1, 2 + 2 * math.sqrt(1 + 1.5 ** 2)
        self.assertAlmostEqual(q, A * (A / P) ** (2 / 3) * math.sqrt(0.001) / 0.025, places=9)
        # 正常水深：反代回去流量应接近 5
        A2, P2 = 3 * h, 3 + 2 * h
        self.assertAlmostEqual(A2 * (A2 / P2) ** (2 / 3) * math.sqrt(0.0005) / 0.014, 5, delta=0.01)
        self.assertAlmostEqual(fr, (5 / 3) / math.sqrt(9.81 * 3 / 3), places=9)
        self.assertEqual(a, 6)

    def test_tax_numbers(self):
        out = self.node(self.load("个税计算") + """
console.log(JSON.stringify([年度个税(0), 年度个税(36000), 年度个税(100000), 年度个税(1000000), 月度预扣(50000, 30000, 1000),
  月度预扣(10000, 30000, 0), 数字转大写金额(123.45), 数字转大写金额(0)]));""")
        self.assertEqual(json.loads(out), [0, 1080, 7480, 268080, 0, 0, "壹佰贰拾叁元肆角伍分", "零元整"])

    def test_string_dict_regexp(self):
        out = self.node(self.load("字典去重", "清单校验") + """
console.log(JSON.stringify([去重拼接("a, b,a,,c"), 去重拼接("x;y;x", ";"), 是合法编码("GC-0001"), 是合法编码("gc-0001"),
  是合法编码("GC-001"), 提取第一个数("长度12.5米，宽3米"), 提取第一个数("无")]));""")
        self.assertEqual(json.loads(out), ["a,b,c", "x;y", True, False, False, "12.5", ""])

    def test_sheet_mock_run(self):
        """用一个假的“工作表”跑转出来的 批量算个税，检查读写单元格的写法能用。"""
        out = self.node(self.load("个税计算") + """
const cells = {"2,2": 160000, "3,2": undefined, "4,2": 90000};
function cell(r, c) { return { Value: () => cells[r + "," + c], set Value2(v) { cells[r + "," + c] = v; },
  End: () => ({ Row: 4 }) }; }
var Cells = { Item: cell }, Rows = { Count: 1048576 }, xlUp = -4162;
批量算个税();
console.log(JSON.stringify([cells["2,3"], cells["2,4"], cells["3,3"], cells["4,3"]]));""")
        self.assertEqual(json.loads(out), [7480, "柒仟肆佰捌拾零元零角零分", None, 900])

    def test_vbx_runtime(self):
        out = self.node(self.load() + """
const a = vbx.dim([1, 3], [1, 2]); a[3][2] = "x";
const b = vbx.redim(a, true, [1, 3], [1, 4]);
console.log(JSON.stringify([
  vbx.Mid("abcdef", 2, 3), vbx.InStr("abcabc", "c"), vbx.InStr(4, "abcabc", "c"), vbx.Left("中文字", 2),
  vbx.Round(2.5), vbx.Round(3.5), vbx.Round(-2.5), vbx.Round(2.675, 2), vbx.Val(" 12 3abc"), vbx.Val("abc"),
  vbx.Format(1234.5, "#,##0.00"), vbx.Format(0.256, "0.0%"), vbx.Format(new Date(2026, 0, 5, 9, 7, 3), "yyyy-mm-dd hh:mm:ss"),
  vbx.Format(new Date(2026, 0, 5), "yyyy年m月d日"), vbx.UBound(a, 1), vbx.UBound(a, 2), vbx.LBound(a), b[3][2], vbx.UBound(b, 2),
  vbx.to2D(vbx.from2D([[1, 2], [3, 4]])), vbx.from2D([[1, 2], [3, 4]])[2][1], vbx.each(vbx.from2D([[1, 2], [3, 4]])),
  vbx.Like("AB-12", "[A-Z][A-Z]-##"), vbx.Like("a.c", "a?c"), vbx.Like("x1", "[!0-9]#"),
  vbx.Split("", ","), vbx.Join(vbx.Split("a,b", ","), "|"), vbx.Replace("aAa", "a", "b"), vbx.CStr(0.1 + 0.2),
  vbx.DateDiff("d", new Date(2026, 0, 1), new Date(2026, 2, 1)), vbx.Month(vbx.DateAdd("m", 1, new Date(2026, 0, 31))),
  vbx.CDbl(new Date(2026, 0, 1)), vbx.dateMinus(new Date(2026, 0, 2), new Date(2026, 0, 1)), vbx.IsNumeric("12.5"), vbx.IsNumeric("")
]));""")
        self.assertEqual(json.loads(out), [
            "bcd", 3, 6, "中文", 2, 4, -2, 2.68, 123, 0, "1,234.50", "25.6%", "2026-01-05 09:07:03", "2026年1月5日",
            3, 2, 1, "x", 4, [[1, 2], [3, 4]], 3, [1, 3, 2, 4], True, True, True, [], "a|b", "bAb", "0.3", 59, 2,
            46023, 1, True, False])


if __name__ == "__main__":
    unittest.main()
