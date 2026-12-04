// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：字典去重（标准模块），来自 08_字典去重.bas
// 体检：一定跑不了 1 处，需要改写 13 处。本文件待办 6 条；转不了的语句原样保留成注释，1 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 按客户汇总金额、字符串去重（合成样例，用了 Dictionary/Collection/On Error GoTo）

function 按客户汇总金额() {
    let d;
    let k;
    let data;
    let i = 0;
    let r = 0;
    let names = new vbx.Collection();
    // TODO: [需复核] 第9行 On Error GoTo 出错 已改成 try/catch：标签 出错 后面的错误处理代码放进了 catch，请复核
    try {
        // TODO: [需复核] 第10行 CreateObject("Scripting.Dictionary") 换成了 vbx.Dictionary（JS 实现）
        d = new vbx.Dictionary();
        // TODO: [需复核] 第11行 一片单元格读进数组：用 vbx.from2D 补成从 1 开始的下标，请在 WPS 里实测返回结构
        data = vbx.from2D(Range("A2:B" + vbx.CStr(Cells.Item(Rows.Count, 1).End(xlUp).Row)).Value());
        const __to1 = vbx.UBound(data, 1);  // VBA 只在循环开始时算一次终值
        for (i = 1; i <= __to1; i++) {
            if (!d.Exists(data[i][1])) {
                d.Add(data[i][1], 0);
                names.Add(data[i][1]);
            }
            d.setItem(data[i][1], d.Item(data[i][1]) + data[i][2]);
        }
        r = 2;
        for (k of vbx.each(d.Keys())) {
            Cells.Item(r, 4).Value2 = k;
            Cells.Item(r, 5).Value2 = d.Item(k);
            r = r + 1;
        }
        Range("G1").Value2 = "客户数：" + vbx.CStr(names.Count) + "，明细：" + vbx.Join(d.Keys(), "、");
        return;
    } catch (__err) {  // 原错误处理标签 出错:
        // TODO: [需改写] 第28行 Err 对象 —— 改成 catch (e) 里的 e.message；Err.Raise 改成 throw new Error("…")。
        MsgBox("汇总出错：" + vbx.CStr(__err.message), jsCritical);
    }
}

function 去重拼接(s, sep = ",") {
    let __ret = "";  // 函数返回值（VBA 里给函数名赋值）
    let arr = [];
    let i = 0;
    let d;
    // TODO: [需复核] 第33行 CreateObject("Scripting.Dictionary") 换成了 vbx.Dictionary（JS 实现）
    d = new vbx.Dictionary();
    arr = vbx.Split(s, sep);
    const __to1 = vbx.UBound(arr);  // VBA 只在循环开始时算一次终值
    for (i = vbx.LBound(arr); i <= __to1; i++) {
        if (vbx.Len(vbx.Trim(arr[i])) > 0) {
            if (!d.Exists(vbx.Trim(arr[i]))) { d.Add(vbx.Trim(arr[i]), 1); }
        }
    }
    __ret = vbx.Join(d.Keys(), sep);
    return __ret;
}

function 打开录入窗体() {
    // TODO: [跑不了] 第44行 显示/隐藏窗体 录入窗体.Show —— VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。
    // 原 VBA：录入窗体.Show
    throw new Error("vba2jsa：原第44行没法自动转换，见上方 TODO");
}
