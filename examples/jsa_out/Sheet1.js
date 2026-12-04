// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：Sheet1（工作表/工作簿模块），来自 10_Sheet1.cls
// 体检：一定跑不了 2 处，需要改写 2 处。本文件待办 6 条；转不了的语句原样保留成注释，1 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// TODO: [需改写] 这是工作表/工作簿模块：事件过程要在 WPS 里重新挂接，国产 Linux 版是否支持要实测。
// Option Explicit（JS 里不需要）
// 工作表事件：C 列录入金额后自动算含税价和时间戳（合成样例）

// TODO: [需改写] 第16行 工作簿/工作表事件过程（Worksheet_Change） —— JSA 也有事件，但写法不同（要在 WPS 里重新挂接），国产 Linux 版是否支持要实测。
function Worksheet_Change(Target) {
    let c;
    // TODO: [需复核] 第18行 Me 转成了 this（本过程里的 Me 都一样）；JSA 里要换成具体对象，如 ActiveSheet 或 Sheets.Item("表名")
    if (Application.Intersect(Target, this.Range("C2:C500")) == null) { return; }
    Application.EnableEvents = false;
    for (c of vbx.each(Application.Intersect(Target, this.Range("C2:C500")))) {
        if (vbx.IsNumeric(c.Value()) && !vbx.isBlank(c.Value())) {
            c.Offset(0, 1).Value2 = vbx.Round(c.Value() * 1.13, 2);
            // TODO: [需改写] 第23行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
            c.Offset(0, 2).Value2 = new Date();
        } else {
            c.Offset(0, 1).ClearContents();
        }
    }
    Application.EnableEvents = true;
}

// TODO: [跑不了] 第31行 ActiveX 控件事件 CommandButton1_Click —— 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。
function CommandButton1_Click() {
    // TODO: [需复核] 第32行 Me 转成了 this（本过程里的 Me 都一样）；JSA 里要换成具体对象，如 ActiveSheet 或 Sheets.Item("表名")
    this.Range("C2:E500").ClearContents();
    // TODO: [跑不了] 第33行 ActiveX 控件 / MSForms 对象 —— 国产 Linux 版 WPS 不支持 ActiveX 控件。工作表上的按钮改成“形状”并指定宏；下拉框改用数据有效性；剪贴板改用单元格中转。
    // 原 VBA：Me.OLEObjects("CheckBox1").Object.Value = False
    throw new Error("vba2jsa：原第33行没法自动转换，见上方 TODO");
}
