# VBA 宏体检报告（目标：国产 Linux 版 WPS JS 宏）

> 由 vba2jsa 0.1.0 生成。只读体检，不改原文件。“一定跑不了”的依据：国产 Linux 版 WPS 没有 VBA，只有 JS 宏，且不支持 Shell、Dir、Open、CreateObject 和 ActiveX/COM。结论供迁移排工作量用，最终以 WPS 里实测为准。

**总评：红：有 52 处在国产 Linux 版 WPS 上一定跑不了，不换做法就不能用**

| 模块 | 类型 | 代码行 | 一定跑不了 | 需要改写 | 可机械转换(行) | 结论 |
|---|---|---:|---:|---:|---:|---|
| 报表汇总 | 标准模块 | 28 | 0 | 1 | 18 | 黄 |
| 批量填表 | 标准模块 | 26 | 0 | 15 | 16 | 黄 |
| 水力计算 | 标准模块 | 59 | 0 | 0 | 28 | 绿 |
| 文件夹遍历 | 标准模块 | 33 | 6 | 3 | 19 | 红 |
| ADO查询 | 标准模块 | 21 | 12 | 2 | 9 | 红 |
| 录入窗体 | 窗体（UserForm） | 25 | 5 | 3 | 14 | 红 |
| 导出文本 | 标准模块 | 42 | 17 | 5 | 19 | 红 |
| 字典去重 | 标准模块 | 40 | 1 | 13 | 21 | 红 |
| 定时与API | 标准模块 | 25 | 9 | 8 | 8 | 红 |
| Sheet1 | 工作表/工作簿模块 | 19 | 2 | 2 | 10 | 红 |
| 个税计算 | 标准模块 | 49 | 0 | 0 | 25 | 绿 |
| 清单校验 | 标准模块 | 41 | 0 | 7 | 22 | 黄 |
| 杂项写法 | 标准模块 | 79 | 0 | 25 | 30 | 黄 |

## 国产 Linux WPS 上一定跑不了（52 处）

| 模块 | 行 | 问题 | 原代码 | 替代办法 |
|---|---:|---|---|---|
| 文件夹遍历 | 12 | Dir 遍历文件夹/判断文件存在 | `f = Dir(folder & "*.xls*")` | Linux 版 JSA 不支持 Dir。做法：让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先把多个文件手工合并成一个工作簿再处理。 |
| 文件夹遍历 | 18 | Dir 遍历文件夹/判断文件存在 | `f = Dir()` | Linux 版 JSA 不支持 Dir。做法：让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先把多个文件手工合并成一个工作簿再处理。 |
| 文件夹遍历 | 26 | FileSystemObject 文件/文件夹操作 | `Set fso = CreateObject("Scripting.FileSystemObject")` | Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。 |
| 文件夹遍历 | 27 | 用到外部对象 fld（FileSystemObject 文件/文件夹操作） | `Set fld = fso.GetFolder(ThisWorkbook.Path)` | Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。 |
| 文件夹遍历 | 29 | 用到外部对象 fld（FileSystemObject 文件/文件夹操作） | `For Each sf In fld.SubFolders` | Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。 |
| 文件夹遍历 | 34 | 用到外部对象 fso（FileSystemObject 文件/文件夹操作） | `If Not fso.FileExists(ThisWorkbook.Path & "\说明.txt") Then` | Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。 |
| ADO查询 | 8 | ADODB 连数据库 | `Set cn = CreateObject("ADODB.Connection")` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 9 | 用到外部对象 cn（ADODB 连数据库） | `cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & …` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 11 | ADODB 连数据库 | `Set rs = CreateObject("ADODB.Recordset")` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 12 | 用到外部对象 rs（ADODB 连数据库） | `rs.Open sql, cn, 1, 1` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 13 | 用到外部对象 rs（ADODB 连数据库） | `Range("A4").CopyFromRecordset rs` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 15 | 用到外部对象 rs（ADODB 连数据库） | `Do Until rs.EOF` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 16 | 用到外部对象 rs（ADODB 连数据库） | `Cells(i, 5).Value = rs!金额 * 1.13` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 17 | 用到外部对象 rs（ADODB 连数据库） | `rs.MoveNext` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 20 | 用到外部对象 rs（ADODB 连数据库） | `rs.Close` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 21 | 用到外部对象 cn（ADODB 连数据库） | `cn.Close` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 22 | 用到外部对象 rs（ADODB 连数据库） | `Set rs = Nothing` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| ADO查询 | 23 | 用到外部对象 cn（ADODB 连数据库） | `Set cn = Nothing` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。 |
| 录入窗体 | 1 | 整个模块是 VBA 窗体（UserForm） | `（窗体模块 录入窗体）` | VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。下面列出的窗体代码仍可参考。 |
| 录入窗体 | 22 | ActiveX 控件事件 CommandButton1_Click | `Private Sub CommandButton1_Click()` | 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。 |
| 录入窗体 | 36 | 加载/卸载窗体（Load/Unload） | `Unload Me` | VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。 |
| 录入窗体 | 39 | ActiveX 控件事件 CommandButton2_Click | `Private Sub CommandButton2_Click()` | 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。 |
| 录入窗体 | 40 | 加载/卸载窗体（Load/Unload） | `Unload Me` | VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。 |
| 导出文本 | 9 | FreeFile/EOF/LOF 文件句柄 | `fn = FreeFile` | 同上：文件读写要改成导入/另存工作表。 |
| 导出文本 | 10 | Open/Print #/Line Input 文本文件读写 | `Open path For Output As #fn` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 17 | Open/Print #/Line Input 文本文件读写 | `Print #fn, s` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 19 | Open/Print #/Line Input 文本文件读写 | `Close #fn` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 20 | Shell 运行外部程序 | `Shell "notepad.exe " & path, vbNormalFocus` | Linux 版 JSA 不支持 Shell。运行外部程序/批处理的步骤要挪到 WPS 外面手工做，或另写独立脚本。 |
| 导出文本 | 25 | FreeFile/EOF/LOF 文件句柄 | `fn = FreeFile` | 同上：文件读写要改成导入/另存工作表。 |
| 导出文本 | 26 | Open/Print #/Line Input 文本文件读写 | `Open "C:\logs\run.log" For Input As #fn` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 28 | FreeFile/EOF/LOF 文件句柄 | `Do While Not EOF(fn)` | 同上：文件读写要改成导入/另存工作表。 |
| 导出文本 | 29 | Open/Print #/Line Input 文本文件读写 | `Line Input #fn, lineText` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 35 | Open/Print #/Line Input 文本文件读写 | `Close #fn` | Linux 版 JSA 不支持 Open 读写文件。读文本：用 WPS“数据→导入数据”把文本导进工作表，宏再处理工作表；写文本：把结果写到新工作表，另存为 CSV/TXT（需实测 SaveAs 的格式参数）。 |
| 导出文本 | 36 | Kill/FileCopy/MkDir 等文件系统操作 | `Kill "C:\logs\run.log"` | Linux 版 JSA 没有这些文件系统语句。删除、复制、建目录的步骤改为手工做，宏只处理表格内容。 |
| 导出文本 | 41 | Outlook 发邮件 | `Set ol = CreateObject("Outlook.Application")` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 导出文本 | 42 | 用到外部对象 m（Outlook 发邮件） | `Set m = ol.CreateItem(0)` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 导出文本 | 43 | 用到外部对象 m（Outlook 发邮件） | `m.To = Range("B1").Value` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 导出文本 | 44 | 用到外部对象 m（Outlook 发邮件） | `m.Subject = "本月报表"` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 导出文本 | 45 | 用到外部对象 m（Outlook 发邮件） | `m.Body = "报表已更新，请查收。"` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 导出文本 | 46 | 用到外部对象 m（Outlook 发邮件） | `m.Send` | 国产系统上没有 Outlook。邮件群发改用单位邮件系统/OA 的批量发送功能，宏只负责把收件人和正文整理到工作表里。 |
| 字典去重 | 44 | 显示/隐藏窗体 录入窗体.Show | `录入窗体.Show` | VBA 窗体（UserForm）不能直接带到国产 Linux 版 WPS。简单输入改用 InputBox；多字段录入改成工作表里的“录入区”加一个按钮；确需窗体，用 WPS JS 宏窗体重做并实测。 |
| 定时与API | 5 | 调用 Windows API：Sleep（kernel32） | `Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwM…` | Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。 |
| 定时与API | 6 | 调用 Windows API：GetUserNameA（advapi32.dl… | `Private Declare PtrSafe Function GetUserNameA Lib "advapi32…` | Windows API 在国产 Linux 上不存在。弄清这个 API 是干什么用的，换成 WPS 对象模型里的办法，或者删掉这一功能。 |
| 定时与API | 8 | 调用 Windows API：Sleep（kernel32） | `Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseco…` | Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。 |
| 定时与API | 15 | Application.OnTime 定时运行 | `Application.OnTime 下次运行, "刷新数据"` | 定时任务在国产 Linux 版 WPS 上不可用。改为人工点按钮运行，或由系统任务计划定时打开文件（需另行配置，不在宏里）。 |
| 定时与API | 20 | Environ 读环境变量 | `who = Environ("USERNAME")` | Linux 版 JSA 没有 Environ。用户名用 Application.UserName；路径改为让用户在单元格里填。 |
| 定时与API | 22 | 调用 Windows API：Sleep | `Sleep 500` | Sleep 暂停：Linux 版 JSA 没有，删掉或拆成两次手工运行；等待外部程序的逻辑要重新设计。 |
| 定时与API | 23 | SendKeys 模拟按键 | `SendKeys "^s", True` | 模拟按键做不了也不可靠。直接调用对应的对象方法（如 .Copy/.PasteSpecial/.Calculate）代替。 |
| 定时与API | 24 | GetSetting/SaveSetting 读写注册表 | `SaveSetting "报表工具", "设置", "上次刷新", CStr(Now)` | Linux 没有注册表。设置项改存到一个隐藏工作表的单元格里。 |
| 定时与API | 30 | Application.OnTime 定时运行 | `Application.OnTime 下次运行, "刷新数据", , False` | 定时任务在国产 Linux 版 WPS 上不可用。改为人工点按钮运行，或由系统任务计划定时打开文件（需另行配置，不在宏里）。 |
| Sheet1 | 31 | ActiveX 控件事件 CommandButton1_Click | `Private Sub CommandButton1_Click()` | 国产 Linux 版 WPS 不支持 ActiveX 控件。按钮改成“形状”并指定宏（把这段代码改成普通函数）。 |
| Sheet1 | 33 | ActiveX 控件 / MSForms 对象 | `Me.OLEObjects("CheckBox1").Object.Value = False` | 国产 Linux 版 WPS 不支持 ActiveX 控件。工作表上的按钮改成“形状”并指定宏；下拉框改用数据有效性；剪贴板改用单元格中转。 |

## 需要改写（84 处）

| 模块 | 行 | 问题 | 原代码 | 替代办法 |
|---|---:|---|---|---|
| 报表汇总 | 21 | 省略了 .Value（默认属性） | `dst.Cells(r, 1) = ws.Name` | JSA 没有默认属性，必须写 .Value2（读写都行）。转换时能看出来的地方已自动补上，请复核。 |
| 批量填表 | 6 | 没写类型或 Variant：data | `Dim data As Variant` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 批量填表 | 9 | 数组下标（outArr） | `Dim outArr() As Variant` | JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。 |
| 批量填表 | 9 | 没写类型或 Variant：outArr | `Dim outArr() As Variant` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 批量填表 | 10 | 把一片单元格读进数组 | `data = Worksheets("名单").Range("A2:D" & Worksheets("名单").Cel…` | VBA 读出的是从 1 开始的二维数组，JSA 是从 0 开始的 JS 数组。转换时用 vbx.from2D 补成从 1 开始，原下标照用；写回时用 vbx.to2D，请在 WPS 里实测返回结构。 |
| 批量填表 | 11 | LBound/UBound 数组边界 | `n = UBound(data, 1)` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 批量填表 | 12 | ReDim 动态数组 | `ReDim outArr(1 To n, 1 To 2)` | 转换时用 vbx.redim 保留原下标；ReDim Preserve 的行为（只能改最后一维）请复核。 |
| 批量填表 | 15 | With 块 | `With tpl` | JS 没有 With。转换时已展开成临时变量（__w1 之类），请复核里面每个以点开头的成员是否都对上了。 |
| 批量填表 | 18 | Format 格式化 | `.Range("D3") = Format(data(i, 3), "0.00")` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 批量填表 | 18 | 省略了 .Value（默认属性） | `.Range("D3") = Format(data(i, 3), "0.00")` | JSA 没有默认属性，必须写 .Value2（读写都行）。转换时能看出来的地方已自动补上，请复核。 |
| 批量填表 | 19 | Format 格式化 | `.Range("B5").Value = "填表日期：" & Format(Date, "yyyy-mm-dd")` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 批量填表 | 19 | 日期函数 | `.Range("B5").Value = "填表日期：" & Format(Date, "yyyy-mm-dd")` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 批量填表 | 27 | Format 格式化 | `ActiveWorkbook.SaveAs ThisWorkbook.Path & "\填好的模板_" & Forma…` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 批量填表 | 27 | 日期函数 | `ActiveWorkbook.SaveAs ThisWorkbook.Path & "\填好的模板_" & Forma…` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 批量填表 | 27 | Windows 路径 | `ActiveWorkbook.SaveAs ThisWorkbook.Path & "\填好的模板_" & Forma…` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| 批量填表 | 28 | 命名参数（:=） | `ActiveWorkbook.Close SaveChanges:=False` | JS 不支持按名字传参。按 JSA 文档里的参数顺序改成位置参数，中间不要的参数写 undefined。 |
| 文件夹遍历 | 9 | Windows 路径 | `folder = "D:\报表\2026年\"` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| 文件夹遍历 | 14 | 命名参数（:=） | `Set wb = Workbooks.Open(folder & f, ReadOnly:=True)` | JS 不支持按名字传参。按 JSA 文档里的参数顺序改成位置参数，中间不要的参数写 undefined。 |
| 文件夹遍历 | 34 | Windows 路径 | `If Not fso.FileExists(ThisWorkbook.Path & "\说明.txt") Then` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| ADO查询 | 9 | Windows 路径 | `cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & …` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| ADO查询 | 16 | ! 写法（rs!字段、Sheets!名称） | `Cells(i, 5).Value = rs!金额 * 1.13` | 改成 .Item("名称") 或 .Fields("字段") 的写法。 |
| 录入窗体 | 19 | Format 格式化 | `Me.TextBox2.Value = Format(Date, "yyyy-mm-dd")` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 录入窗体 | 19 | 日期函数 | `Me.TextBox2.Value = Format(Date, "yyyy-mm-dd")` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 录入窗体 | 29 | With 块 | `With Worksheets("台账")` | JS 没有 With。转换时已展开成临时变量（__w1 之类），请复核里面每个以点开头的成员是否都对上了。 |
| 导出文本 | 8 | Format 格式化 | `path = ThisWorkbook.Path & "\导出_" & Format(Now, "yyyymmdd_h…` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 导出文本 | 8 | 日期函数 | `path = ThisWorkbook.Path & "\导出_" & Format(Now, "yyyymmdd_h…` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 导出文本 | 8 | Windows 路径 | `path = ThisWorkbook.Path & "\导出_" & Format(Now, "yyyymmdd_h…` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| 导出文本 | 26 | Windows 路径 | `Open "C:\logs\run.log" For Input As #fn` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| 导出文本 | 36 | Windows 路径 | `Kill "C:\logs\run.log"` | 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。 |
| 字典去重 | 6 | 没写类型或 Variant：k | `Dim d As Object, k As Variant` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 字典去重 | 7 | 没写类型或 Variant：data | `Dim data As Variant, i As Long, r As Long` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 字典去重 | 8 | Collection/Dictionary 集合 | `Dim names As New Collection` | JS 用数组或 Map：c.Add x→arr.push(x)，c.Count→arr.length，c(i)→arr[i-1]（Collection 从 1 开始）；字典见 Scripting.Dictionary 那条。 |
| 字典去重 | 9 | On Error 错误处理 | `On Error GoTo 出错` | JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。 |
| 字典去重 | 10 | Scripting.Dictionary 字典 | `Set d = CreateObject("Scripting.Dictionary")` | 改用 JS 自带的 Map：d.Exists(k)→d.has(k)，d(k)=v→d.set(k, v)，d(k)→d.get(k)，d.Keys→[...d.keys()]，d.Count→d.size。 |
| 字典去重 | 10 | CreateObject 本身（国产 Linux 版 JSA 不支持，但有现成… | `Set d = CreateObject("Scripting.Dictionary")` | convert 会自动换成 vbx 里的 JS 实现（用法和原来一样）；手改的话：改用 JS 自带的 Map：d.Exists(k)→d.has(k)，d(k)=v→d.set(k, v)，d(k)→d.get(k)，d.Keys→[...d.keys()]，d.Count→d.size。 |
| 字典去重 | 11 | 把一片单元格读进数组 | `data = Range("A2:B" & Cells(Rows.Count, 1).End(xlUp).Row).V…` | VBA 读出的是从 1 开始的二维数组，JSA 是从 0 开始的 JS 数组。转换时用 vbx.from2D 补成从 1 开始，原下标照用；写回时用 vbx.to2D，请在 WPS 里实测返回结构。 |
| 字典去重 | 12 | LBound/UBound 数组边界 | `For i = 1 To UBound(data, 1)` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 字典去重 | 28 | Err 对象 | `MsgBox "汇总出错：" & Err.Description, vbCritical` | 改成 catch (e) 里的 e.message；Err.Raise 改成 throw new Error("…")。 |
| 字典去重 | 32 | 数组下标（arr） | `Dim arr() As String, i As Long, d As Object` | JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。 |
| 字典去重 | 33 | Scripting.Dictionary 字典 | `Set d = CreateObject("Scripting.Dictionary")` | 改用 JS 自带的 Map：d.Exists(k)→d.has(k)，d(k)=v→d.set(k, v)，d(k)→d.get(k)，d.Keys→[...d.keys()]，d.Count→d.size。 |
| 字典去重 | 33 | CreateObject 本身（国产 Linux 版 JSA 不支持，但有现成… | `Set d = CreateObject("Scripting.Dictionary")` | convert 会自动换成 vbx 里的 JS 实现（用法和原来一样）；手改的话：改用 JS 自带的 Map：d.Exists(k)→d.has(k)，d(k)=v→d.set(k, v)，d(k)→d.get(k)，d.Keys→[...d.keys()]，d.Count→d.size。 |
| 字典去重 | 35 | LBound/UBound 数组边界 | `For i = LBound(arr) To UBound(arr)` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 定时与API | 4 | 条件编译 #If | `#If VBA7 Then` | JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。 |
| 定时与API | 7 | 条件编译 #If | `#Else` | JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。 |
| 定时与API | 9 | 条件编译 #If | `#End If` | JS 没有条件编译，只保留在国产系统上要用的那一段（通常 Win64/VBA7 分支都不要了）。 |
| 定时与API | 14 | 日期函数 | `下次运行 = Now + TimeValue("00:10:00")` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 定时与API | 21 | Format 格式化 | `Range("A1").Value = "刷新人：" & who & "  时间：" & Format(Now, "y…` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 定时与API | 21 | 日期函数 | `Range("A1").Value = "刷新人：" & who & "  时间：" & Format(Now, "y…` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 定时与API | 24 | 日期函数 | `SaveSetting "报表工具", "设置", "上次刷新", CStr(Now)` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 定时与API | 29 | On Error 错误处理 | `On Error Resume Next` | JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。 |
| Sheet1 | 16 | 工作簿/工作表事件过程（Worksheet_Change） | `Private Sub Worksheet_Change(ByVal Target As Range)` | JSA 也有事件，但写法不同（要在 WPS 里重新挂接），国产 Linux 版是否支持要实测。 |
| Sheet1 | 23 | 日期函数 | `c.Offset(0, 2).Value = Now` | JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。 |
| 清单校验 | 7 | Like 模糊匹配 | `是合法编码 = code Like "[A-Z][A-Z]-####"` | 转换时用 vbx.Like 近似实现（* ? # [ ]），请复核模式串。 |
| 清单校验 | 12 | VBScript.RegExp 正则 | `Set re = CreateObject("VBScript.RegExp")` | 改用 JS 自带的 RegExp：re.Pattern/Global/IgnoreCase→new RegExp(pattern, "gi")，re.Test(s)→re.test(s)，re.Replace(s, r)→s.replace(re, r)，re.Execute(s)→s.matchAll(re)。 |
| 清单校验 | 12 | CreateObject 本身（国产 Linux 版 JSA 不支持，但有现成… | `Set re = CreateObject("VBScript.RegExp")` | convert 会自动换成 vbx 里的 JS 实现（用法和原来一样）；手改的话：改用 JS 自带的 RegExp：re.Pattern/Global/IgnoreCase→new RegExp(pattern, "gi")，re.Test(s)→re.test(s)，re.Replace(s, r)→s.replace(re, r)，… |
| 清单校验 | 25 | 数组下标（parts） | `Dim parts() As String` | JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。 |
| 清单校验 | 26 | On Error 错误处理 | `On Error Resume Next` | JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。 |
| 清单校验 | 32 | GoTo/GoSub 跳转 | `GoTo 下一行` | JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。 |
| 清单校验 | 35 | LBound/UBound 数组边界 | `If UBound(parts) <> 2 Then` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 杂项写法 | 3 | Option Compare Text 不区分大小写比较 | `Option Compare Text` | JS 字符串比较区分大小写，比较前统一 .toUpperCase()。 |
| 杂项写法 | 5 | 自定义类型 Type | `Private Type 测点` | JS 用普通对象 {a: 0, b: ""} 代替。 |
| 杂项写法 | 16 | 数组下标（名单） | `Public 名单() As String` | JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。 |
| 杂项写法 | 18 | 类模块写法（Property/事件） | `Public Property Get 总数() As Long` | 改写成 JS 的 class（get/set 属性），事件改成回调函数。 |
| 杂项写法 | 22 | 类模块写法（Property/事件） | `Public Property Let 总数(ByVal v As Long)` | 改写成 JS 的 class（get/set 属性），事件改成回调函数。 |
| 杂项写法 | 26 | Static 静态局部变量 | `Static Sub 累加()` | JS 没有静态局部变量，挪到函数外面作为模块级变量。 |
| 杂项写法 | 32 | 没写类型或 Variant：x | `Dim x As Variant` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 杂项写法 | 44 | Like 模糊匹配 | `Case v Like "A*", "B?": 判断 = "字母开头"` | 转换时用 vbx.Like 近似实现（* ? # [ ]），请复核模式串。 |
| 杂项写法 | 50 | 数组下标（a） | `Dim a() As Long, i As Integer, s As String, d As Date, t As…` | JS 数组从 0 开始。转换时按原上界多开一格（vbx.dim），原来的下标照用，循环边界不用改；但写回单元格、Join、For Each 时要注意第 0 格是空的。 |
| 杂项写法 | 50 | 没写类型或 Variant：k | `Dim a() As Long, i As Integer, s As String, d As Date, t As…` | JS 没有类型。数字和文字混用时 + 号会变成拼接，从单元格读出的数要用 Number() 转一下再算。 |
| 杂项写法 | 51 | ReDim 动态数组 | `ReDim a(1 To 3)` | 转换时用 vbx.redim 保留原下标；ReDim Preserve 的行为（只能改最后一维）请复核。 |
| 杂项写法 | 52 | ReDim 动态数组 | `ReDim Preserve a(1 To UBound(a) + 2)` | 转换时用 vbx.redim 保留原下标；ReDim Preserve 的行为（只能改最后一维）请复核。 |
| 杂项写法 | 52 | LBound/UBound 数组边界 | `ReDim Preserve a(1 To UBound(a) + 2)` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 杂项写法 | 55 | Format 格式化 | `s = "他说""你好""" & vbTab & Left$(s, 2) & Format$(d, "yyyy/mm/…` | 转换时用 vbx.Format，只支持常见格式（0.00、#,##0、0%、yyyy-mm-dd、hh:mm:ss），其他格式要手改。 |
| 杂项写法 | 60 | LBound/UBound 数组边界 | `For i = UBound(k) To LBound(k) Step -1` | 转换时用 vbx.UBound/vbx.LBound 保持原值；如果数组是你自己用 JS 新建的，要改成 .length - 1。 |
| 杂项写法 | 67 | With 块 | `With ActiveSheet` | JS 没有 With。转换时已展开成临时变量（__w1 之类），请复核里面每个以点开头的成员是否都对上了。 |
| 杂项写法 | 68 | With 块 | `With .Range("A1")` | JS 没有 With。转换时已展开成临时变量（__w1 之类），请复核里面每个以点开头的成员是否都对上了。 |
| 杂项写法 | 69 | 省略了 .Value（默认属性） | `.Value = [B2] + 1` | JSA 没有默认属性，必须写 .Value2（读写都行）。转换时能看出来的地方已自动补上，请复核。 |
| 杂项写法 | 72 | 省略了 .Value（默认属性） | `.Cells(1, 2) = Sheets("数据").[C3]` | JSA 没有默认属性，必须写 .Value2（读写都行）。转换时能看出来的地方已自动补上，请复核。 |
| 杂项写法 | 74 | Evaluate / Application.Run / CallByName | `Application.Run "别的宏", 1` | JSA 里这些写法是否可用要实测；Run 调别的工作簿里的宏在国产系统上基本不可用，改成把代码合进来。 |
| 杂项写法 | 75 | Evaluate / Application.Run / CallByName | `x = Evaluate("SUM(1,2)")` | JSA 里这些写法是否可用要实测；Run 调别的工作簿里的宏在国产系统上基本不可用，改成把代码合进来。 |
| 杂项写法 | 80 | GoTo/GoSub 跳转 | `GoSub 子程序` | JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。 |
| 杂项写法 | 81 | Err 对象 | `Err.Raise 513, , "自定义错误"` | 改成 catch (e) 里的 e.message；Err.Raise 改成 throw new Error("…")。 |
| 杂项写法 | 82 | On Error 错误处理 | `On Error GoTo 0` | JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。 |
| 杂项写法 | 86 | GoTo/GoSub 跳转 | `Return` | JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。 |

## 可以机械转换（convert 会自动处理）

- **报表汇总**：Cells(i,j)/Sheets(x) → .Item(...) 7 处（行 10、15、21、22、23、27…）；Dim → let 4 处（行 6、7、8、9）；& 拼接 → + 3 处（行 17、28、30）；.Value → .Value()/.Value2 3 处（行 22、23、27）；If/ElseIf → if 2 处（行 14、16）；注释 1 处（行 3）；Sub/Function → function 1 处（行 5）；For Each → for 1 处（行 13）；MsgBox 常量 vbXxx → jsXxx 1 处（行 30）
- **批量填表**：.Value → .Value()/.Value2 6 处（行 10、16、17、19、22、25）；Dim → let 5 处（行 6、7、8、9、12）；& 拼接 → + 3 处（行 10、19、27）；Cells(i,j)/Sheets(x) → .Item(...) 3 处（行 10、13、25）；注释 1 处（行 3）；Sub/Function → function 1 处（行 5）；For → for 1 处（行 14）
- **水力计算**：Sub/Function → function 6 处（行 6、19、28、41、46、63）；VBA 内置函数 → vbx 兼容函数 5 处（行 22、23、38、43、60）；^ 乘方 → Math.pow 4 处（行 13、22、23、38）；If/ElseIf → if 4 处（行 33、42、53、58）；Dim → let 3 处（行 30、49、64）；注释 2 处（行 3、48）；Select Case → if/else if 2 处（行 7、20）；Do/While 循环 → while 2 处（行 66、70）；.Value → .Value()/.Value2 2 处（行 66、67）；Cells(i,j)/Sheets(x) → .Item(...) 2 处（行 66、67）；Const → const 1 处（行 4）；For → for 1 处（行 51）
- **文件夹遍历**：Dim → let 5 处（行 6、7、8、24、25）；Cells(i,j)/Sheets(x) → .Item(...) 5 处（行 10、15、16、30、31）；& 拼接 → + 3 处（行 12、14、34）；Sub/Function → function 2 处（行 5、23）；Do/While 循环 → while 2 处（行 13、19）；.Value → .Value()/.Value2 2 处（行 30、31）；注释 1 处（行 3）；For Each → for 1 处（行 29）；If/ElseIf → if 1 处（行 34）
- **ADO查询**：Dim → let 2 处（行 6、7）；& 拼接 → + 2 处（行 9、10）；.Value → .Value()/.Value2 2 处（行 10、16）；Do/While 循环 → while 2 处（行 15、19）；注释 1 处（行 3）；Sub/Function → function 1 处（行 5）；Cells(i,j)/Sheets(x) → .Item(...) 1 处（行 16）
- **录入窗体**：.Value → .Value()/.Value2 6 处（行 19、24、31、32、33、34）；Cells(i,j)/Sheets(x) → .Item(...) 6 处（行 29、30、31、32、33、34）；Sub/Function → function 3 处（行 16、22、39）；VBA 内置函数 → vbx 兼容函数 2 处（行 24、33）；注释 1 处（行 14）；Dim → let 1 处（行 23）；If/ElseIf → if 1 处（行 24）；MsgBox 常量 vbXxx → jsXxx 1 处（行 25）
- **导出文本**：Dim → let 4 处（行 6、7、24、40）；& 拼接 → + 4 处（行 8、14、15、20）；Sub/Function → function 3 处（行 5、23、39）；For → for 2 处（行 11、13）；Cells(i,j)/Sheets(x) → .Item(...) 2 处（行 14、31）；If/ElseIf → if 2 处（行 15、30）；Do/While 循环 → while 2 处（行 28、34）；.Value → .Value()/.Value2 2 处（行 31、43）；注释 1 处（行 3）；VBA 内置函数 → vbx 兼容函数 1 处（行 30）
- **字典去重**：VBA 内置函数 → vbx 兼容函数 5 处（行 25、34、36、37、40）；Dim → let 4 处（行 6、7、8、32）；.Value → .Value()/.Value2 4 处（行 11、21、22、25）；Sub/Function → function 3 处（行 5、31、43）；& 拼接 → + 3 处（行 11、25、28）；Cells(i,j)/Sheets(x) → .Item(...) 3 处（行 11、21、22）；If/ElseIf → if 3 处（行 13、36、37）；For → for 2 处（行 12、35）；注释 1 处（行 3）；For Each → for 1 处（行 20）；MsgBox 常量 vbXxx → jsXxx 1 处（行 28）
- **定时与API**：Sub/Function → function 3 处（行 13、18、28）；Dim → let 2 处（行 11、19）；注释 1 处（行 3）；& 拼接 → + 1 处（行 21）；.Value → .Value()/.Value2 1 处（行 21）；VBA 内置函数 → vbx 兼容函数 1 处（行 24）
- **Sheet1**：.Value → .Value()/.Value2 4 处（行 21、22、23、33）；Sub/Function → function 2 处（行 16、31）；If/ElseIf → if 2 处（行 18、21）；VBA 内置函数 → vbx 兼容函数 2 处（行 21、22）；注释 1 处（行 14）；Dim → let 1 处（行 17）；For Each → for 1 处（行 20）
- **个税计算**：VBA 内置函数 → vbx 兼容函数 6 处（行 20、26、35、38、40、51）；Dim → let 5 处（行 6、24、31、32、48）；Sub/Function → function 4 处（行 5、23、30、47）；Cells(i,j)/Sheets(x) → .Item(...) 4 处（行 49、51、52、53）；If/ElseIf → if 3 处（行 7、36、51）；注释 2 处（行 3、29）；Do/While 循环 → while 2 处（行 38、43）；.Value → .Value()/.Value2 2 处（行 52、53）；Select Case → if/else if 1 处（行 11）；& 拼接 → + 1 处（行 40）；For → for 1 处（行 50）
- **清单校验**：Cells(i,j)/Sheets(x) → .Item(...) 7 处（行 27、29、30、34、36、39…）；.Value → .Value()/.Value2 5 处（行 17、29、34、39、40）；VBA 内置函数 → vbx 兼容函数 5 处（行 29、34、39、40、46）；If/ElseIf → if 4 处（行 15、29、35、45）；Sub/Function → function 3 处（行 5、10、23）；Dim → let 3 处（行 11、24、25）；注释 2 处（行 3、6）；& 拼接 → + 2 处（行 44、45）；For → for 1 处（行 28）；MsgBox 常量 vbXxx → jsXxx 1 处（行 46）
- **杂项写法**：Dim → let 7 处（行 15、16、27、32、50、51…）；Sub/Function → function 6 处（行 18、22、26、31、38、49）；If/ElseIf → if 5 处（行 39、40、41、61、65）；& 拼接 → + 2 处（行 55、56）；VBA 内置函数 → vbx 兼容函数 2 处（行 55、59）；Do/While 循环 → while 2 处（行 63、66）；注释 1 处（行 4）；Const → const 1 处（行 14）；For Each → for 1 处（行 33）；Select Case → if/else if 1 处（行 42）；^ 乘方 → Math.pow 1 处（行 56）；For → for 1 处（行 60）；.Value → .Value()/.Value2 1 处（行 69）；Cells(i,j)/Sheets(x) → .Item(...) 1 处（行 72）

## 下一步

1. 先处理“一定跑不了”的：这些不是改语法能解决的，要换做法（替代办法列在表里）。
2. 运行 `python vba2jsa.py convert <文件> -o 输出目录` 生成 JS 宏草稿，搜索 `TODO:` 逐条处理。
3. 草稿贴进 WPS 的 JS 宏编辑器，用一份复制出来的数据逐个函数实测，和原 Excel 的结果对一遍。
