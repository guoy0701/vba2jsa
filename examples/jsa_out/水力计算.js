// ===== vba2jsa 0.1.0 转出的 WPS JS 宏（JSA）草稿 =====
// 原模块：水力计算（标准模块），来自 03_水力计算.bas
// 体检：一定跑不了 0 处，需要改写 0 处。本文件待办 0 条；转不了的语句原样保留成注释，0 处加了 throw，跑到那里会报错停下。
// 不保证和原 VBA 语义等价：先搜 TODO 逐条处理，再在 WPS 里用复制出来的数据逐个函数实测，和原 Excel 结果对一遍。
// 依赖 vbx.js（VBA 兼容函数）：把 vbx.js 一起放进 WPS JS 宏工程（单独一个模块）。
// Option Explicit（JS 里不需要）
// 明渠均匀流计算（合成样例）：曼宁公式 Q = A * R^(2/3) * S^(1/2) / n
const G = 9.81;

function 过水面积(断面, b, h, m = 0) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    {
        let __s1 = 断面;  // Select Case
        if (__s1 == "矩形") {
            __ret = b * h;
        } else if (__s1 == "梯形") {
            __ret = (b + m * h) * h;
        } else if (__s1 == "三角形") {
            __ret = m * Math.pow(h, 2);
        } else {
            __ret = 0;
        }
    }
    return __ret;
}

function 湿周(断面, b, h, m = 0) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    {
        let __s1 = 断面;  // Select Case
        if (__s1 == "矩形") {
            __ret = b + 2 * h;
        } else if (__s1 == "梯形") {
            __ret = b + 2 * h * Math.sqrt(1 + Math.pow(m, 2));
        } else if (__s1 == "三角形") {
            __ret = 2 * h * Math.sqrt(1 + Math.pow(m, 2));
        } else {
            __ret = 0;
        }
    }
    return __ret;
}

function 曼宁流量(断面, b, h, m, n, i) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    let A = 0;
    let R = 0;
    let P = 0;
    A = 过水面积(断面, b, h, m);
    P = 湿周(断面, b, h, m);
    if (P <= 0 || n <= 0) {
        __ret = 0;
        return __ret;
    }
    R = A / P;
    __ret = A * Math.pow(R, (2 / 3)) * Math.sqrt(i) / n;
    return __ret;
}

function 弗劳德数(Q, A, B) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    if (A <= 0 || B <= 0) {
        __ret = 0;
        return __ret;
    }
    __ret = (Q / A) / Math.sqrt(G * A / B);
    return __ret;
}

function 正常水深(断面, b, m, n, i, Q) {
    let __ret = 0;  // 函数返回值（VBA 里给函数名赋值）
    let lo = 0;
    let hi = 0;
    let mid_ = 0;
    let k = 0;
    // 二分法试算正常水深
    lo = 0.0001;
    hi = 20;
    for (k = 1; k <= 100; k++) {
        mid_ = (lo + hi) / 2;
        if (曼宁流量(断面, b, mid_, m, n, i) > Q) {
            hi = mid_;
        } else {
            lo = mid_;
        }
        if (hi - lo < 0.000001) { break; }
    }
    __ret = vbx.Round((lo + hi) / 2, 4);
    return __ret;
}

function 批量计算流量() {
    let r = 0;
    r = 2;
    while (!vbx.isBlank(Cells.Item(r, 1).Value())) {
        Cells.Item(r, 7).Value2 = 曼宁流量(Cells.Item(r, 1).Value(), Cells.Item(r, 2).Value(), Cells.Item(r, 3).Value(), Cells.Item(r, 4).Value(), Cells.Item(r, 5).Value(), Cells.Item(r, 6).Value());
        r = r + 1;
    }
}
