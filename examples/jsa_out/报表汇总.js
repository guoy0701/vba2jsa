// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：报表汇总（标准模块），来自 01_报表汇总.bas
// 体检：一定跑不了 0 处，需要改写 1 处。本文件待办 0 条；转不了的语句原样保留成注释，0 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 把每个分公司工作表 B 列的金额汇总到“汇总”表（合成样例）

function 汇总各表() {
    let ws;
    let dst;
    let r = 0;
    let lastRow = 0;
    let total = 0;
    dst = Worksheets.Item("汇总");
    dst.Range("A2:C100").ClearContents();
    r = 2;
    for (ws of vbx.each(ThisWorkbook.Worksheets)) {
        if (ws.Name != "汇总") {
            lastRow = ws.Cells.Item(ws.Rows.Count, 2).End(xlUp).Row;
            if (lastRow >= 2) {
                total = Application.WorksheetFunction.Sum(ws.Range("B2:B" + lastRow));
            } else {
                total = 0;
            }
            dst.Cells.Item(r, 1).Value2 = ws.Name;
            dst.Cells.Item(r, 2).Value2 = total;
            dst.Cells.Item(r, 3).Value2 = lastRow - 1;
            r = r + 1;
        }
    }
    dst.Cells.Item(r, 1).Value2 = "合计";
    dst.Cells.Item(r, 2).Formula = "=SUM(B2:B" + (r - 1) + ")";
    dst.Columns.Item("A:C").AutoFit();
    MsgBox("汇总完成，共 " + (r - 2) + " 个分表", jsInformation, "报表汇总");
}
