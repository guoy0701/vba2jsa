// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：ADO查询（标准模块），来自 05_ADO查询.bas
// 体检：一定跑不了 12 处，需要改写 2 处。本文件待办 14 条；转不了的语句原样保留成注释，11 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 用 ADO 连 Access 台账查数据（合成样例）

function 查询台账() {
    let cn;
    let rs;
    let sql = "";
    let i = 0;
    // TODO: [跑不了] 第8行 ADODB 连数据库 —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：Set cn = CreateObject("ADODB.Connection")
    throw new Error("vba2jsa：原第8行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第9行 用到外部对象 cn（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // TODO: [需改写] 第9行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    // 原 VBA：cn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & ThisWorkbook.Path & "\台账.accdb"
    throw new Error("vba2jsa：原第9行没法自动转换，见上方 TODO");
    sql = "SELECT 编号, 名称, 金额 FROM 合同 WHERE 金额 > " + vbx.CStr(Range("B1").Value());
    // TODO: [跑不了] 第11行 ADODB 连数据库 —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：Set rs = CreateObject("ADODB.Recordset")
    throw new Error("vba2jsa：原第11行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第12行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：rs.Open sql, cn, 1, 1
    throw new Error("vba2jsa：原第12行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第13行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：Range("A4").CopyFromRecordset rs
    throw new Error("vba2jsa：原第13行没法自动转换，见上方 TODO");
    i = 4;
    // TODO: [跑不了] 第15行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    while (!(rs.EOF)) {
        // TODO: [跑不了] 第16行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
        // TODO: [需改写] 第16行 ! 写法（rs!字段、Sheets!名称） —— 改成 .Item("名称") 或 .Fields("字段") 的写法。
        // 原 VBA：Cells(i, 5).Value = rs!金额 * 1.13
        throw new Error("vba2jsa：原第16行没法自动转换，见上方 TODO");
        // TODO: [跑不了] 第17行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
        // 原 VBA：rs.MoveNext
        throw new Error("vba2jsa：原第17行没法自动转换，见上方 TODO");
        i = i + 1;
    }
    // TODO: [跑不了] 第20行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：rs.Close
    throw new Error("vba2jsa：原第20行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第21行 用到外部对象 cn（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：cn.Close
    throw new Error("vba2jsa：原第21行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第22行 用到外部对象 rs（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：Set rs = Nothing
    throw new Error("vba2jsa：原第22行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第23行 用到外部对象 cn（ADODB 连数据库） —— 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统或数据库导出 Excel/CSV，再用宏处理工作表；必须实时查库的，改由服务器端脚本出报表。
    // 原 VBA：Set cn = Nothing
    throw new Error("vba2jsa：原第23行没法自动转换，见上方 TODO");
}
