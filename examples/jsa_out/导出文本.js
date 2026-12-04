// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：导出文本（标准模块），来自 07_导出文本.bas
// 体检：一定跑不了 17 处，需要改写 5 处。本文件待办 21 条；转不了的语句原样保留成注释，16 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 导出 CSV、读日志、发邮件（合成样例，全是国产 Linux WPS 上跑不了的写法）

function 导出CSV() {
    let fn = 0;
    let r = 0;
    let c = 0;
    let s = "";
    let path = "";
    // TODO: [需改写] 第8行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
    // TODO: [需改写] 第8行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    path = vbx.CStr(ThisWorkbook.Path) + "\\导出_" + vbx.Format(new Date(), "yyyymmdd_hhnnss") + ".csv";
    // TODO: [跑不了] 第9行 FreeFile/EOF/LOF 文件句柄 —— 同上：文件读写要改成导入/另存工作表。
    // 原 VBA：fn = FreeFile
    throw new Error("vba2jsa：原第9行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第10行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
    // 原 VBA：Open path For Output As #fn
    throw new Error("vba2jsa：原第10行没法自动转换，见上方 TODO");
    for (r = 1; r <= ActiveSheet.UsedRange.Rows.Count; r++) {
        s = "";
        for (c = 1; c <= 5; c++) {
            s = s + vbx.CStr(Cells.Item(r, c).Text);
            if (c < 5) { s = s + ","; }
        }
        // TODO: [跑不了] 第17行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
        // 原 VBA：Print #fn, s
        throw new Error("vba2jsa：原第17行没法自动转换，见上方 TODO");
    }
    // TODO: [跑不了] 第19行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
    // 原 VBA：Close #fn
    throw new Error("vba2jsa：原第19行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第20行 Shell 运行外部程序 —— Linux 版 JSA 不支持 Shell。运行外部程序/批处理的步骤要挪到 WPS 外面手工做，或另写独立脚本。
    // 原 VBA：Shell "notepad.exe " & path, vbNormalFocus
    throw new Error("vba2jsa：原第20行没法自动转换，见上方 TODO");
}

function 读入日志() {
    let fn = 0;
    let lineText = "";
    let r = 0;
    // TODO: [跑不了] 第25行 FreeFile/EOF/LOF 文件句柄 —— 同上：文件读写要改成导入/另存工作表。
    // 原 VBA：fn = FreeFile
    throw new Error("vba2jsa：原第25行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第26行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
    // TODO: [需改写] 第26行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    // 原 VBA：Open "C:\logs\run.log" For Input As #fn
    throw new Error("vba2jsa：原第26行没法自动转换，见上方 TODO");
    r = 1;
    // TODO: [跑不了] 第28行 FreeFile/EOF/LOF 文件句柄 —— 同上：文件读写要改成导入/另存工作表。
    while (!EOF(fn)) {
        // TODO: [跑不了] 第29行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
        // 原 VBA：Line Input #fn, lineText
        throw new Error("vba2jsa：原第29行没法自动转换，见上方 TODO");
        if (vbx.InStr(lineText, "ERROR") > 0) {
            Cells.Item(r, 1).Value2 = lineText;
            r = r + 1;
        }
    }
    // TODO: [跑不了] 第35行 Open/Print #/Line Input 文本文件读写 —— Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。
    // 原 VBA：Close #fn
    throw new Error("vba2jsa：原第35行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第36行 Kill/FileCopy/MkDir 等文件系统操作 —— Linux 版 JSA 没有这些文件系统语句。删除、复制、建目录的步骤改为手工做，宏只处理表格内容。
    // TODO: [需改写] 第36行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    // 原 VBA：Kill "C:\logs\run.log"
    throw new Error("vba2jsa：原第36行没法自动转换，见上方 TODO");
}

function 邮件通知() {
    let ol;
    let m;
    // TODO: [跑不了] 第41行 Outlook 发邮件 —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：Set ol = CreateObject("Outlook.Application")
    throw new Error("vba2jsa：原第41行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第42行 用到外部对象 m（Outlook 发邮件） —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：Set m = ol.CreateItem(0)
    throw new Error("vba2jsa：原第42行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第43行 用到外部对象 m（Outlook 发邮件） —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：m.To = Range("B1").Value
    throw new Error("vba2jsa：原第43行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第44行 用到外部对象 m（Outlook 发邮件） —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：m.Subject = "本月报表"
    throw new Error("vba2jsa：原第44行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第45行 用到外部对象 m（Outlook 发邮件） —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：m.Body = "报表已更新，请查收。"
    throw new Error("vba2jsa：原第45行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第46行 用到外部对象 m（Outlook 发邮件） —— 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。
    // 原 VBA：m.Send
    throw new Error("vba2jsa：原第46行没法自动转换，见上方 TODO");
}
