// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：杂项写法（标准模块），来自 13_杂项写法.bas
// 体检：一定跑不了 0 处，需要改写 25 处。本文件待办 18 条；转不了的语句原样保留成注释，3 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// TODO: [需改写] 第3行 Option Compare Text 不区分大小写比较 —— JS 字符串比较区分大小写，比较前统一 .toUpperCase()。
// Option Compare Text
// 各种少见写法的合成样例，用来检查转换器不会崩、转不了的会老实标出来
// TODO: [需改写] 第5行 自定义类型 Type —— JS 用普通对象 {a: 0, b: ""} 代替。
// TODO: [需复核] 第5行 自定义类型 Type 测点 没有转换，改成普通对象 {字段: 值}
// Private Type 测点
    // 编号 As String
    // 读数 As Double
// End Type
// Enum 状态（枚举值转成了下面的常量）
const 正常 = 1;
const 预警 = 正常 + 1;
const 报警 = 10;
// End Enum
const 上限 = 100;
const 下限 = -5;
let 计数 = 0;
var 名单 = [];

// TODO: [需改写] 第18行 类模块写法（Property/事件） —— 改写成 JS 的 class（get/set 属性），事件改成回调函数。
// TODO: [需复核] 第18行 类模块的 Property Get 总数 先转成了普通函数 get_总数，要手工改写成 class 的 get/set
function get_总数() {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    __ret = 计数;
    return __ret;
}

// TODO: [需改写] 第22行 类模块写法（Property/事件） —— 改写成 JS 的 class（get/set 属性），事件改成回调函数。
// TODO: [需复核] 第22行 类模块的 Property Let 总数 先转成了普通函数 let_总数，要手工改写成 class 的 get/set
function let_总数(v) {
    计数 = v;
}

// TODO: [需改写] 第26行 Static 静态局部变量 —— JS 没有静态局部变量，挪到函数外面作为模块级变量。
// TODO: [需复核] 第26行 Static 过程：里面的局部变量在 JS 里不会保留上次的值
function 累加() {
    let n = 0;
    n = n + 1;
}

function 合计(...xs) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    let x;
    for (x of vbx.each(xs)) {
        __ret = __ret + x;
    }
    return __ret;
}

function 判断(v, 严格 = false) {
    let __ret = "";  // 函数返回值（VBA 里给函数名赋值）
    if ((严格 === undefined)) { 严格 = false; }
    if (vbx.isBlank(v)) { __ret = "空"; } else { __ret = "有值"; }
    if (v > 上限) { if (严格) { __ret = "超上限"; } else { __ret = "偏大"; } }
    {
        let __s1 = true;  // Select Case
        if (v < 下限) {
            __ret = "偏小";
        // TODO: [需改写] 第44行 Like 模糊匹配 —— 转换时用 vbx.Like 近似实现（* ? # [ ]），请复核模式串。
        } else if (vbx.Like(v, "A*") || "B?") {
            __ret = "字母开头";
        } else if (__s1 >= "a" && __s1 <= "m") {
            __ret = "前半";
        }
    }
    return __ret;
}

function 各种语句() {
    let a = [];
    let i = 0;
    let s = "";
    let d;
    let t = {};
    let k;
    let x;  // 原代码没有 Dim 的变量，转换时补上
    a = vbx.dim([1, 3]);
    a = vbx.redim(a, true, [1, vbx.UBound(a) + 2]);
    a[5] = 0xFF + 1.5E+3 - 0o17;
    d = vbx.datePlus(vbx.CDate("1/15/2026"), 30);
    s = "他说\"你好\"" + "\t" + vbx.Left(s, 2) + vbx.Format(d, "yyyy/mm/dd");
    s = s + vbx.CStr(-Math.pow(i, 2)) + vbx.CStr((!(i > 3) && i < 9)) + vbx.CStr((Math.trunc(5 / 2))) + vbx.CStr((7 % 3));
    t.编号 = "P-01";
    k = [1, "二", 3];
    Debug.Print("长度", vbx.Len(s), k[1]);
    const __to1 = vbx.LBound(k);  // VBA 只在循环开始时算一次终值
    for (i = vbx.UBound(k); i >= __to1; i--) {
        if (i == 1) { break; }
    }
    do {
        i = i + 1;
        if (i > 10) { break; }
    } while (true);
    {
        let __w2 = ActiveSheet;  // With
        {
            let __w3 = __w2.Range("A1");  // With
            __w3.Value2 = Range("B2").Value() + 1;
            __w3.Font.Bold = true;
        }  // End With
        // TODO: [需复核] 第72行 转换器看不懂这一句（看不懂这部分：.[C3]），原样保留
        // 原 VBA：.Cells(1, 2) = Sheets("数据").[C3]
        throw new Error("vba2jsa：原第72行没法自动转换，见上方 TODO");
    }  // End With
    // TODO: [需改写] 第74行 Evaluate / Application.Run / CallByName —— JSA 里这些写法是否可用要实测；Run 调别的工作簿里的宏在国产系统上基本不可用，改成把代码合进来。
    Application.Run("别的宏", 1);
    // TODO: [需改写] 第75行 Evaluate / Application.Run / CallByName —— JSA 里这些写法是否可用要实测；Run 调别的工作簿里的宏在国产系统上基本不可用，改成把代码合进来。
    x = Evaluate("SUM(1,2)");
    累加();
    累加();
    // TODO: [需复核] 第78行 Erase 改成了赋空数组；固定大小的数组在 VBA 里是清零，用到的话要改成重新 vbx.dim(...)
    a = [];
    s = "";
    // TODO: [需改写] 第80行 GoTo/GoSub 跳转 —— JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。
    // 原 VBA：GoSub 子程序
    throw new Error("vba2jsa：原第80行没法自动转换，见上方 TODO");
    // TODO: [需改写] 第81行 Err 对象 —— 改成 catch (e) 里的 e.message；Err.Raise 改成 throw new Error("…")。
    throw new Error("自定义错误");
    // On Error GoTo 0（恢复默认报错，JS 不需要）
    debugger;
    // TODO: [需复核] 第84行 End 会结束整个宏；JS 里只能结束当前函数
    return;
    // 标签 子程序:（JS 没有 GoTo，跳到这里的地方已标 TODO）
    // TODO: [需改写] 第86行 GoTo/GoSub 跳转 —— JS 没有 GoTo。改成 if/else、提前 return、循环里的 continue/break，或拆成小函数。
    // 原 VBA：Return
    throw new Error("vba2jsa：原第86行没法自动转换，见上方 TODO");
}
