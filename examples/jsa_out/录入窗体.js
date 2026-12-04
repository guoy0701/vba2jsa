// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：录入窗体（窗体（UserForm）），来自 06_录入窗体.frm
// 体检：一定跑不了 5 处，需要改写 3 处。本文件待办 7 条；转不了的语句原样保留成注释，2 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// TODO: [跑不了] 这是 VBA 窗体（UserForm）模块。VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。
// Option Explicit（JS 里不需要）
// 合同录入窗体（合成样例）

function UserForm_Initialize() {
    // TODO: [需复核] 第17行 Me 转成了 this（本过程里的 Me 都一样）；JSA 里要换成具体对象，如 ActiveSheet 或 Sheets.Item("表名")
    this.ComboBox1.AddItem("工程类");
    this.ComboBox1.AddItem("服务类");
    // TODO: [需改写] 第19行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
    this.TextBox2.Value2 = vbx.Format(vbx.Date(), "yyyy-mm-dd");
}

// TODO: [跑不了] 第22行 ActiveX 控件事件 CommandButton1_Click —— 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。
function CommandButton1_Click() {
    let r = 0;
    // TODO: [需复核] 第24行 Me 转成了 this（本过程里的 Me 都一样）；JSA 里要换成具体对象，如 ActiveSheet 或 Sheets.Item("表名")
    if (vbx.isBlank(vbx.Trim(this.TextBox1.Value()))) {
        MsgBox("合同名称不能为空", jsExclamation);
        this.TextBox1.SetFocus();
        return;
    }
    {
        let __w1 = Worksheets.Item("台账");  // With
        r = __w1.Cells.Item(__w1.Rows.Count, 1).End(xlUp).Row + 1;
        __w1.Cells.Item(r, 1).Value2 = this.TextBox1.Value();
        __w1.Cells.Item(r, 2).Value2 = this.ComboBox1.Value();
        __w1.Cells.Item(r, 3).Value2 = Number(this.TextBox3.Value());
        __w1.Cells.Item(r, 4).Value2 = this.TextBox2.Value();
    }  // End With
    // TODO: [跑不了] 第36行 加载/卸载窗体（Load/Unload） —— VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。
    // 原 VBA：Unload Me
    throw new Error("vba2jsa：原第36行没法自动转换，见上方 TODO");
}

// TODO: [跑不了] 第39行 ActiveX 控件事件 CommandButton2_Click —— 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。
function CommandButton2_Click() {
    // TODO: [跑不了] 第40行 加载/卸载窗体（Load/Unload） —— VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。
    // 原 VBA：Unload Me
    throw new Error("vba2jsa：原第40行没法自动转换，见上方 TODO");
}
