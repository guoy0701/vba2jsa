# -*- coding: utf-8 -*-
"""重新生成 examples/合成演示.xlsm：把几个合成样例宏塞进一个最小的 .xlsm 外壳。

只为演示 extract（Excel/WPS 不一定能打开这个外壳）。用法：python examples/make_demo_xlsm.py
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import test_vba2jsa as T  # noqa: E402

PICK = ("报表汇总", "水力计算", "文件夹遍历", "录入窗体")

mods = [m for m in T.sample_modules() if m[0] in PICK]
vba_bin = T.build_cfb(T.build_vba_streams(mods))
out = os.path.join(HERE, "合成演示.xlsm")
with open(out, "wb") as f:
    f.write(T.build_ooxml(vba_bin))
print("已生成", out, "，含模块：", "、".join(m[0] for m in mods))
