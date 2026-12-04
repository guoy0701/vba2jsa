# vba2jsa：单位换了国产系统，Excel 宏全挂了？先体检，再转 JS 宏草稿

**给谁用**：单位电脑换成麒麟/统信 + WPS 以后，手里那些 Excel 宏（报表汇总、批量填表、工程计算、个税表……）一点就报错的科员、财务、工程师。

国产 Linux 上的 WPS **没有 VBA，只有 JS 宏（JSA）**；而且 Linux 版 JSA 还不支持 `Shell`、`Dir`、`Open`、`CreateObject`，ActiveX 控件、Windows API 也都没有。所以迁移不是“换个语法”这么简单：有的宏改改语法就能跑，有的必须换做法。vba2jsa 帮你先把账算清楚：

1. **extract**：从 `.xlsm / .xlsb / .xls / .xlam / .docm / .doc` 里把 VBA 源码取出来（不用装 Excel，不用 oletools），也接受导出的 `.bas / .cls / .frm`。
2. **audit**：逐模块体检，分三档——**一定跑不了 / 需要改写 / 可以机械转换**，每条给行号、原代码和替代办法，输出 Markdown 或 JSON。
3. **convert**：把能机械转换的部分转成 WPS JS 宏草稿；转不了的原样保留成注释，加 `// TODO:` 写清原因，必要时加一句 `throw`，**跑到那里会报错停下，绝不假装转好了**。

只用 Python 标准库（3.8+），单文件，MIT 许可。只读：不改你的原文件。

## 三条命令

```bash
# 1) 看看文件里有哪些宏模块
python vba2jsa.py extract --list 报表.xlsm

# 2) 体检，报告写到 体检报告.md（也可以给一个目录，批量体检整个共享盘）
python vba2jsa.py audit 报表.xlsm -o 体检报告.md

# 3) 转成 JS 宏草稿，输出到 jsa_out/（每个模块一个 .js，外加 vbx.js 兼容函数和体检报告）
python vba2jsa.py convert 报表.xlsm -o jsa_out
```

其他用法：

- `extract 报表.xlsm -o src/`：每个模块导出成一个 `.bas/.cls/.frm`（UTF-8），方便放进版本管理或发给同事看。
- `audit 目录/ --format json -o 报告.json`：给脚本用的 JSON。
- `audit 目录/ --fail-on-blocker`：有“一定跑不了”的项时退出码为 2，可以拿来批量筛文件。扫目录时没宏或损坏的文件会跳过并在屏幕上提示，不会让整批停下。

## 体检报告长什么样

对 `examples/macros/` 里 13 个合成样例宏的体检（完整报告：[`examples/sample-report.md`](examples/sample-report.md)）：

> **总评：红：有 52 处在国产 Linux 版 WPS 上一定跑不了，不换做法就不能用**

| 模块 | 类型 | 代码行 | 一定跑不了 | 需要改写 | 可机械转换(行) | 结论 |
|---|---|---:|---:|---:|---:|---|
| 报表汇总 | 标准模块 | 28 | 0 | 1 | 18 | 黄 |
| 水力计算 | 标准模块 | 59 | 0 | 0 | 28 | 绿 |
| 文件夹遍历 | 标准模块 | 33 | 6 | 3 | 19 | 红 |
| ADO查询 | 标准模块 | 21 | 12 | 2 | 9 | 红 |
| 录入窗体 | 窗体（UserForm） | 25 | 5 | 3 | 14 | 红 |
| 个税计算 | 标准模块 | 49 | 0 | 0 | 25 | 绿 |

“一定跑不了”的每一条都带行号和替代办法，例如：

| 模块 | 行 | 问题 | 原代码 | 替代办法 |
|---|---:|---|---|---|
| 文件夹遍历 | 12 | Dir 遍历文件夹/判断文件存在 | `f = Dir(folder & "*.xls*")` | Linux 版 JSA 不支持 Dir。让用户把要处理的文件路径列在工作表一列里，宏逐行 Workbooks.Open（需实测）；或先手工合并成一个工作簿再处理。 |
| ADO查询 | 8 | ADODB 连数据库 | `Set cn = CreateObject("ADODB.Connection")` | 国产 Linux 版 WPS 不能用 ADO 连 Access/SQL Server。改成先从业务系统导出 Excel/CSV，再用宏处理工作表。 |
| 定时与API | 15 | Application.OnTime 定时运行 | `Application.OnTime 下次运行, "刷新数据"` | 改为人工点按钮运行，或由系统任务计划定时打开文件。 |
| 定时与API | 24 | GetSetting/SaveSetting 读写注册表 | `SaveSetting "报表工具", "设置", …` | Linux 没有注册表。设置项改存到一个隐藏工作表的单元格里。 |

“需要改写”的同样逐条列出：

| 模块 | 行 | 问题 | 原代码 | 替代办法 |
|---|---:|---|---|---|
| 报表汇总 | 21 | 省略了 .Value（默认属性） | `dst.Cells(r, 1) = ws.Name` | JSA 没有默认属性，必须写 .Value2。转换时能看出来的地方已自动补上，请复核。 |
| 字典去重 | 9 | On Error 错误处理 | `On Error GoTo 出错` | JS 用 try { … } catch (e) { … }。On Error Resume Next 要逐句判断哪一句可能出错再单独包 try，不要整段吞错。 |
| 批量填表 | 27 | Windows 路径 | `ActiveWorkbook.SaveAs ThisWorkbook.Path & "\填好的模板_" …` | 国产系统是 Linux 路径，没有 C:\ 和 \\服务器。路径改成从单元格读取，分隔符用 / 。 |

最后一节列出每个模块哪些行可以机械转换（Dim→let、& → +、Select Case → if/else if、`^` → Math.pow……），convert 会自动处理。

### 三档是怎么分的

| 档 | 含义 | 典型写法 |
|---|---|---|
| 一定跑不了（红） | 国产 Linux 版 WPS 上没有这个能力，改语法没用，要换做法 | `Declare`/Windows API、`CreateObject` 的 FSO/ADODB/Outlook/WScript/Shell.Application、`Shell`、`Dir`、`Open … For Input/Output`、`Line Input`/`Print #`、`Kill`/`FileCopy`/`MkDir`、`Environ`、注册表、ActiveX 控件、UserForm、`Application.OnTime`、`SendKeys` |
| 需要改写（黄） | 能在 JS 里实现，但语义有差别，转换后必须人看 | 省略 `.Value`、数组下标从 1 开始/`ReDim`/`UBound`、`With` 块、`Variant`/没写类型、`On Error Resume Next`/`GoTo`、`Collection`、`Scripting.Dictionary`、`VBScript.RegExp`、命名参数 `:=`、日期运算、`Format`、`Like`、Windows 路径、工作表事件 |
| 可以机械转换（绿） | 一一对应，convert 直接转 | `Sub/Function`→`function`、`Dim`→`let`、`Const`、`&`→`+`、注释、`If/ElseIf`、`Select Case`、`For`/`For Each`/`Do While`/`Do Until`、`Range(...).Value`→`.Value()`/`.Value2`、`Cells(i, j)`→`Cells.Item(i, j)`、常见内置函数 |

## 转出来的 JS 长什么样

原 VBA（`examples/macros/01_报表汇总.bas` 节选）：

```vb
For Each ws In ThisWorkbook.Worksheets
    If ws.Name <> "汇总" Then
        lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
        ...
        dst.Cells(r, 1) = ws.Name
        dst.Cells(r, 2).Value = total
```

convert 结果（`examples/jsa_out/报表汇总.js`）：

```js
for (ws of vbx.each(ThisWorkbook.Worksheets)) {
    if (ws.Name != "汇总") {
        lastRow = ws.Cells.Item(ws.Rows.Count, 2).End(xlUp).Row;
        ...
        dst.Cells.Item(r, 1).Value2 = ws.Name;
        dst.Cells.Item(r, 2).Value2 = total;
```

转不了的地方长这样（`examples/jsa_out/导出文本.js`）：

```js
    // TODO: [跑不了] 第20行 Shell 运行外部程序 —— Linux 版 JSA 不支持 Shell。运行外部程序/批处理的步骤要挪到 WPS 外面手工做，或另写独立脚本。
    // 原 VBA：Shell "notepad.exe " & path, vbNormalFocus
    throw new Error("vba2jsa：原第20行没法自动转换，见上方 TODO");
```

每个 .js 文件开头会写清：一定跑不了几处、需要改写几处、本文件待办几条、加了几处 throw。

**vbx.js**：转出的代码会调用 `vbx.Mid`、`vbx.Format`、`vbx.UBound`、`vbx.Dictionary` 等兼容函数，尽量照 VBA 的行为写（下标从 1 开始的 `Mid/InStr`、银行家舍入的 `Round`、从 1 开始的数组下标……）。在 WPS 的 JS 宏编辑器里新建一个模块，把 `vbx.js` 全部贴进去，和转出的模块放在同一个工程里。

## 迁移建议的顺序

1. 先跑 audit，把“一定跑不了”的项拿给业务负责人看：这些要换做法（导出 CSV 再处理、改成按钮手工运行、交给 OA 发邮件……），先定方案再动手。
2. 绿色和黄色的模块跑 convert，搜 `TODO:` 逐条处理。
3. 草稿贴进 WPS JS 宏编辑器，**用一份复制出来的数据**逐个函数实测，和原 Excel 的结果对一遍（尤其是金额、日期、四舍五入）。
4. 红色太多、又离不开（比如实时连 SQL Server、调用设计软件）的，老老实实留一台 Windows 机，比硬改省事。

## 局限（请务必看）

- **不保证语义等价**。这是“迁移草稿 + 待办清单”生成器，不是编译器。转出来的代码必须在 WPS 里实测。
- 本工具在没有 WPS 的电脑上开发和测试；JSA 的对象模型细节（某些方法的参数顺序、日期在单元格里读出来是数字还是 Date、`Range.Value()` 读一片区域的返回结构）以 WPS 官方文档和实测为准，报告里凡是拿不准的都标了“请实测/请复核”。
- “一定跑不了”的判断依据是公开资料：国产 Linux 版 WPS 只有 JS 宏，Linux 版 JSA 不支持 Shell、Dir、Open、CreateObject（ExcelHome 论坛实测帖等），WPS 官网也说调用 ActiveX、COM、Windows API 的复杂宏建议仍用 Microsoft Excel。WPS 以后版本可能补上部分能力，届时以实测为准。
- extract 按 [MS-CFB] 和 [MS-OVBA] 公开规范从零实现，测试用的宏文件是按规范现造的（见 `examples/make_demo_xlsm.py`）；另用 XlsxWriter 3.3.5 源码包里两份真实 Excel 生成的 vbaProject.bin（`examples/vbaProject.bin`、`examples/vbaProject_custom_ui.bin`，后者由 Mac 版 Excel 生成）测过，模块名、模块种类和源码全部正确取出。**还没有拿大量真实 Office 文件验证过**。遇到读不出的文件，可以先在 Excel 的 VBA 编辑器里“导出文件”成 .bas/.cls/.frm 再体检。
- 加了密码保护的 VBA 工程：源码本身没加密，通常照样能读出来；但请只处理你有权处理的文件。
- 不处理 p-code（VBA 的编译缓存），也不处理 Excel 4.0 宏表（XLM）。
- 窗体（UserForm）只体检和转代码部分，界面布局不转。

## 测试

```bash
python -m unittest test_vba2jsa -v
```

35 项测试全部离线：OVBA 压缩/解压往返、用规范现造的 .xlsm/.xls/.docm（含 GBK/UTF-8 代码页、超过 4096 字节的模块）测 extract、13 个样例宏的体检结果、convert 的各种语句。本机有 Node 时还会：对转出的每个 .js 做 `node --check` 语法检查，并且真跑水力计算（曼宁公式）、个税计算、字符串/字典/正则函数，和 Python 算的结果对数；没有 Node 时这些测试自动跳过（unittest 会显示 skipped）。

## 样例

`examples/macros/` 里 13 个合成样例宏（全部为本项目从零编写，不含任何单位的真实代码）：

| 文件 | 内容 | 体检结论 |
|---|---|---|
| 01_报表汇总.bas | 各分表金额汇总到总表 | 黄 |
| 02_批量填表.bas | 按名单逐行填模板、收集结果、另存 | 黄 |
| 03_水力计算.bas | 明渠均匀流：曼宁公式、二分法试算正常水深、弗劳德数 | 绿 |
| 04_文件夹遍历.bas | Dir + FileSystemObject 遍历文件夹 | 红 |
| 05_ADO查询.bas | ADODB 连 Access 查数据 | 红 |
| 06_录入窗体.frm | UserForm 录入窗体 | 红 |
| 07_导出文本.bas | Open/Print # 导 CSV、读日志、Shell、Outlook 发邮件 | 红 |
| 08_字典去重.bas | Dictionary、Collection、On Error GoTo、调用窗体 | 红 |
| 09_定时与API.bas | Declare、OnTime、SendKeys、注册表、Environ、条件编译 #If | 红 |
| 10_Sheet1.cls | 工作表事件、ActiveX 按钮 | 红 |
| 11_个税计算.bas | 综合所得个税（7 级超额累进）、累计预扣、金额大写 | 绿 |
| 12_清单校验.bas | Like、RegExp、On Error Resume Next、GoTo | 黄 |
| 13_杂项写法.bas | Type、Enum、Property、ParamArray、Static、Option Compare Text 等少见写法 | 黄 |

`examples/合成演示.xlsm` 是把其中 4 个模块塞进最小 .xlsm 外壳的演示文件（只给 extract 用，Excel 不一定能打开），`examples/extracted/` 是从它导出的源码，`examples/jsa_out/` 是 convert 的完整输出。

## 许可

MIT License，见 [LICENSE](LICENSE)。

## 作者

格里灰丝 · [myagilab.com](https://myagilab.com)：做 AI 落地和业务自动化。有问题欢迎提 Issue。
