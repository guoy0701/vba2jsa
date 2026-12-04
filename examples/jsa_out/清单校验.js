// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：清单校验（标准模块），来自 12_清单校验.bas
// 体检：一定跑不了 0 处，需要改写 7 处。本文件待办 4 条；转不了的语句原样保留成注释，0 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 编码格式校验、拆分字段（合成样例，用了 Like、RegExp、On Error Resume Next 和 GoTo）

function 是合法编码(code) {
    let __ret = false;  // 函数返回值（VBA 里给函数名赋值）
    // 编码规则：两位大写字母 + 横杠 + 四位数字，如 GC-0001
    // TODO: [需改写] 第7行 Like 模糊匹配 —— 转换时用 vbx.Like 近似实现（* ? # [ ]），请复核模式串。
    __ret = vbx.Like(code, "[A-Z][A-Z]-####");
    return __ret;
}

function 提取第一个数(s) {
    let __ret = "";  // 函数返回值（VBA 里给函数名赋值）
    let re;
    let ms;
    // TODO: [需复核] 第12行 CreateObject("VBScript.RegExp") 换成了 vbx.RegExp（JS 实现，用的是 JS 正则语法）
    re = new vbx.RegExp();
    re.Pattern = "\\d+(\\.\\d+)?";
    re.Global = false;
    if (re.Test(s)) {
        ms = re.Execute(s);
        __ret = ms.Item(0).Value();
    } else {
        __ret = "";
    }
    return __ret;
}

function 校验清单() {
    let r = 0;
    let last = 0;
    let msg = "";
    let bad = 0;
    let parts = [];
    // TODO: [需改写] 第26行 On Error 错误处理 —— JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。
    // On Error Resume Next（已去掉：JS 没有，出错会直接停下，见 TODO）
    last = Cells.Item(Rows.Count, 1).End(xlUp).Row;
    for (r = 2; r <= last; r++) {
        if (!是合法编码(vbx.Trim(Cells.Item(r, 1).Value()))) {
            Cells.Item(r, 1).Interior.Color = 65535;
            bad = bad + 1;
            // TODO: [需复核] 第32行 GoTo 下一行 改成了 continue（标签就在 Next 前面），请复核
            continue;
        }
        parts = vbx.Split(Cells.Item(r, 2).Value(), "/");
        if (vbx.UBound(parts) != 2) {
            Cells.Item(r, 2).Interior.Color = 65535;
            bad = bad + 1;
        } else {
            Cells.Item(r, 3).Value2 = vbx.Join(parts, "-");
            Cells.Item(r, 4).Value2 = vbx.Replace(vbx.UCase(vbx.Left(parts[0], 3)), " ", "");
        }
        // 标签 下一行:（JS 没有 GoTo，跳到这里的地方已标 TODO）
    }
    msg = "共检查 " + (last - 1) + " 行，发现 " + bad + " 处问题";
    if (bad > 0) { msg = msg + "\r\n" + "黄色单元格需要人工核对"; }
    MsgBox(msg, (bad > 0 ? jsExclamation : jsInformation));
}
