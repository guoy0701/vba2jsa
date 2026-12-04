// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：批量填表（标准模块），来自 02_批量填表.bas
// 体检：一定跑不了 0 处，需要改写 15 处。本文件待办 4 条；转不了的语句原样保留成注释，0 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 按名单逐行把数据填进“模板”表，算出结果后收集到“结果”表（合成样例）

function 按名单批量填表() {
    let data;
    let i = 0;
    let n = 0;
    let tpl;
    let outArr = [];
    // TODO: [需复核] 第10行 一片单元格读进数组：用 vbx.from2D 补成从 1 开始的下标，请在 WPS 里实测返回结构
    data = vbx.from2D(Worksheets.Item("名单").Range("A2:D" + vbx.CStr(Worksheets.Item("名单").Cells.Item(Rows.Count, 1).End(xlUp).Row)).Value());
    n = vbx.UBound(data, 1);
    outArr = vbx.dim([1, n], [1, 2]);
    tpl = Worksheets.Item("模板");
    for (i = 1; i <= n; i++) {
        {
            let __w1 = tpl;  // With
            __w1.Range("B2").Value2 = data[i][1];
            __w1.Range("B3").Value2 = data[i][2];
            __w1.Range("D3").Value2 = vbx.Format(data[i][3], "0.00");
            // TODO: [需改写] 第19行 日期函数 —— JS 的日期是 Date 对象，不能直接 +1 加一天；读写单元格时日期可能是数字序号也可能是 Date，要在 WPS 里实测后再定。
            __w1.Range("B5").Value2 = "填表日期：" + vbx.Format(vbx.Date(), "yyyy-mm-dd");
            __w1.Calculate();
            outArr[i][1] = data[i][1];
            outArr[i][2] = __w1.Range("F10").Value();
        }  // End With
    }
    Worksheets.Item("结果").Range("A2").Resize(n, 2).Value2 = vbx.to2D(outArr);
    tpl.Copy();
    // TODO: [需改写] 第27行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    ActiveWorkbook.SaveAs(vbx.CStr(ThisWorkbook.Path) + "\\填好的模板_" + vbx.Format(new Date(), "yyyymmdd") + ".xlsx");
    // TODO: [需复核] 第28行 命名参数（SaveChanges）已按 Excel 的参数顺序改成位置参数，请在 WPS 里实测
    ActiveWorkbook.Close(/*SaveChanges*/ false);
}
