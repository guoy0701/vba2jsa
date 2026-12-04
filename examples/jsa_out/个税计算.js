// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：个税计算（标准模块），来自 11_个税计算.bas
// 体检：一定跑不了 0 处，需要改写 0 处。本文件待办 0 条；转不了的语句原样保留成注释，0 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 综合所得年度个税（7 级超额累进）和金额大写，纯计算（合成样例）

function 年度个税(应纳税所得额) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    let 税率 = 0;
    let 速算扣除 = 0;
    if (应纳税所得额 <= 0) {
        __ret = 0;
        return __ret;
    }
    {
        let __s1 = 应纳税所得额;  // Select Case
        if (__s1 <= 36000) {
            税率 = 0.03;
            速算扣除 = 0;
        } else if (__s1 <= 144000) {
            税率 = 0.1;
            速算扣除 = 2520;
        } else if (__s1 <= 300000) {
            税率 = 0.2;
            速算扣除 = 16920;
        } else if (__s1 <= 420000) {
            税率 = 0.25;
            速算扣除 = 31920;
        } else if (__s1 <= 660000) {
            税率 = 0.3;
            速算扣除 = 52920;
        } else if (__s1 <= 960000) {
            税率 = 0.35;
            速算扣除 = 85920;
        } else {
            税率 = 0.45;
            速算扣除 = 181920;
        }
    }
    __ret = vbx.Round(应纳税所得额 * 税率 - 速算扣除, 2);
    return __ret;
}

function 月度预扣(累计收入, 累计扣除, 已预缴) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    let t = 0;
    t = 年度个税(累计收入 - 累计扣除) - 已预缴;
    __ret = (t > 0 ? t : 0);
    return __ret;
}

// 简化版金额大写：逐位翻译，不合并连续的零，只用来演示转换
function 数字转大写金额(x) {
    let __ret = "";  // 函数返回值（VBA 里给函数名赋值）
    let digits = "";
    let units = "";
    let s = "";
    let n = 0;
    let i = 0;
    let d = 0;
    digits = "零壹贰叁肆伍陆柒捌玖";
    units = "分角元拾佰仟万拾佰仟亿";
    n = vbx.CLng(vbx.Round(x * 100, 0));
    if (n == 0) {
        __ret = "零元整";
        return __ret;
    }
    i = 1;
    while (n > 0 && i <= vbx.Len(units)) {
        d = n % 10;
        s = vbx.Mid(digits, d + 1, 1) + vbx.Mid(units, i, 1) + s;
        n = Math.trunc(n / 10);
        i = i + 1;
    }
    __ret = s;
    return __ret;
}

function 批量算个税() {
    let r = 0;
    let last = 0;
    last = Cells.Item(Rows.Count, 1).End(xlUp).Row;
    for (r = 2; r <= last; r++) {
        if (!vbx.IsEmpty(Cells.Item(r, 2).Value())) {
            Cells.Item(r, 3).Value2 = 年度个税(Cells.Item(r, 2).Value() - 60000);
            Cells.Item(r, 4).Value2 = 数字转大写金额(Cells.Item(r, 3).Value());
        }
    }
}
