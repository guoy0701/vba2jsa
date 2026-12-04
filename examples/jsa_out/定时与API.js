// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：定时与API（标准模块），来自 09_定时与API.bas
// 体检：一定跑不了 9 处，需要改写 8 处。本文件待办 15 条；转不了的语句原样保留成注释，6 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 定时刷新、调 Windows API、读注册表（合成样例）
// TODO: [需改写] 第4行 条件编译 #If —— JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。
// #If VBA7 Then（条件编译，JS 没有，见 TODO）
// TODO: [跑不了] 第5行 调用 Windows API：Sleep（kernel32） —— Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。
// 原 VBA：Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
// TODO: [跑不了] 第6行 调用 Windows API：GetUserNameA（advapi32.dll） —— Windows API 在国产 Linux 上不存在。弄清这个 API 是干什么用的，换成 WPS 对象模型里的办法，或者删掉这一功能。
// 原 VBA：Private Declare PtrSafe Function GetUserNameA Lib "advapi32.dll" (ByVal lpBuffer As String, nSize As Long) As Long
// TODO: [需改写] 第7行 条件编译 #If —— JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。
// #Else（条件编译，JS 没有，见 TODO）
// TODO: [跑不了] 第8行 调用 Windows API：Sleep（kernel32） —— Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。
// 原 VBA：Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
// TODO: [需改写] 第9行 条件编译 #If —— JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。
// #End If（条件编译，JS 没有，见 TODO）

var 下次运行;

function 启动定时刷新() {
    // TODO: [需改写] 第14行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
    下次运行 = vbx.datePlus(new Date(), vbx.TimeValue("00:10:00"));
    // TODO: [跑不了] 第15行 Application.OnTime 定时运行 —— 定时任务在国产 Linux 版 WPS 上不可用。改为人工点按钮运行，或由系统任务计划定时打开文件（需另行配置，不在宏里）。
    // 原 VBA：Application.OnTime 下次运行, "刷新数据"
    throw new Error("vba2jsa：原第15行没法自动转换，见上方 TODO");
}

function 刷新数据() {
    let who = "";
    // TODO: [跑不了] 第20行 Environ 读环境变量 —— Linux 版 JSA 没有 Environ。用户名用 Application.UserName；路径改为让用户在单元格里填。
    // 原 VBA：who = Environ("USERNAME")
    throw new Error("vba2jsa：原第20行没法自动转换，见上方 TODO");
    // TODO: [需改写] 第21行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
    Range("A1").Value2 = "刷新人：" + who + "  时间：" + vbx.Format(new Date(), "yyyy-mm-dd hh:mm:ss");
    // TODO: [跑不了] 第22行 调用 Windows API：Sleep —— Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。
    // 原 VBA：Sleep 500
    throw new Error("vba2jsa：原第22行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第23行 SendKeys 模拟按键 —— 模拟按键做不了也不可靠。直接调用对应的对象方法（如 .Copy/.PasteSpecial/.Calculate）代替。
    // 原 VBA：SendKeys "^s", True
    throw new Error("vba2jsa：原第23行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第24行 GetSetting/SaveSetting 读写注册表 —— Linux 没有注册表。设置项改存到一个隐藏工作表的单元格里。
    // 原 VBA：SaveSetting "报表工具", "设置", "上次刷新", CStr(Now)
    throw new Error("vba2jsa：原第24行没法自动转换，见上方 TODO");
    启动定时刷新();
}

function 停止定时() {
    // TODO: [需改写] 第29行 On Error 错误处理 —— JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。
    // On Error Resume Next（已去掉：JS 没有，出错会直接停下，见 TODO）
    // TODO: [跑不了] 第30行 Application.OnTime 定时运行 —— 定时任务在国产 Linux 版 WPS 上不可用。改为人工点按钮运行，或由系统任务计划定时打开文件（需另行配置，不在宏里）。
    // 原 VBA：Application.OnTime 下次运行, "刷新数据", , False
    throw new Error("vba2jsa：原第30行没法自动转换，见上方 TODO");
}
