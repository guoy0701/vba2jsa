// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：文件夹遍历（标准模块），来自 04_文件夹遍历.bas
// 体检：一定跑不了 6 处，需要改写 3 处。本文件待办 9 条；转不了的语句原样保留成注释，4 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 合并一个文件夹里所有工作簿的数据（合成样例，用了 Dir 和 FileSystemObject）

function 合并文件夹内工作簿() {
    let folder = "";
    let f = "";
    let wb;
    let dst;
    let r = 0;
    // TODO: [需改写] 第9行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    folder = "D:\\报表\\2026年\\";
    dst = ThisWorkbook.Worksheets.Item("合并");
    r = 2;
    // TODO: [跑不了] 第12行 Dir 遍历文件夹/判断文件存在 —— Linux 版 JSA 不支持 Dir。做法：让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先把多个文件手工合并成一个工作簿再处理。
    // 原 VBA：f = Dir(folder & "*.xls*")
    throw new Error("vba2jsa：原第12行没法自动转换，见上方 TODO");
    while (!vbx.isBlank(f)) {
        // TODO: [需复核] 第14行 命名参数（ReadOnly）已按 Excel 的参数顺序改成位置参数，请在 WPS 里实测
        wb = Workbooks.Open(folder + f, undefined, /*ReadOnly*/ true);
        wb.Worksheets.Item(1).UsedRange.Offset(1, 0).Copy(dst.Cells.Item(r, 1));
        r = dst.Cells.Item(dst.Rows.Count, 1).End(xlUp).Row + 1;
        wb.Close(false);
        // TODO: [跑不了] 第18行 Dir 遍历文件夹/判断文件存在 —— Linux 版 JSA 不支持 Dir。做法：让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先把多个文件手工合并成一个工作簿再处理。
        // 原 VBA：f = Dir()
        throw new Error("vba2jsa：原第18行没法自动转换，见上方 TODO");
    }
    MsgBox("合并完成");
}

function 列出子文件夹() {
    let fso;
    let fld;
    let sf;
    let i = 0;
    // TODO: [跑不了] 第26行 FileSystemObject 文件/文件夹操作 —— Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。
    // 原 VBA：Set fso = CreateObject("Scripting.FileSystemObject")
    throw new Error("vba2jsa：原第26行没法自动转换，见上方 TODO");
    // TODO: [跑不了] 第27行 用到外部对象 fld（FileSystemObject 文件/文件夹操作） —— Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。
    // 原 VBA：Set fld = fso.GetFolder(ThisWorkbook.Path)
    throw new Error("vba2jsa：原第27行没法自动转换，见上方 TODO");
    i = 1;
    // TODO: [跑不了] 第29行 用到外部对象 fld（FileSystemObject 文件/文件夹操作） —— Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。
    for (sf of vbx.each(fld.SubFolders)) {
        Cells.Item(i, 1).Value2 = sf.Name;
        Cells.Item(i, 2).Value2 = sf.Size;
        i = i + 1;
    }
    // TODO: [跑不了] 第34行 用到外部对象 fso（FileSystemObject 文件/文件夹操作） —— Linux 版 JSA 不支持 CreateObject，也没有文件系统对象。把要处理的文件路径列在工作表一列里，用 Workbooks.Open 逐个打开（需实测）；或先手工把文件合并/导入到工作表再处理。
    // TODO: [需改写] 第34行 Windows 路径 —— 国产系统是 Linux 路径（如 /home/用户名/文档/…），没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 Application.PathSeparator 或直接写 /。
    if (!fso.FileExists(vbx.CStr(ThisWorkbook.Path) + "\\说明.txt")) {
        Debug.Print("没有说明文件");
    }
}
