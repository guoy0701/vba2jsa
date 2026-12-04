// vbx.js —— vba2jsa 生成的 WPS JS 宏草稿用到的 VBA 兼容函数（MIT License）
// 用法：在 WPS 的 JS 宏编辑器里新建一个模块，把本文件全部内容贴进去，和转出的模块放在同一个工程。
// 这些函数尽量照 VBA 的行为写（下标从 1 开始的 Mid/InStr、银行家舍入的 Round 等），但不保证完全一致，请实测。
var vbx = (function () {
  "use strict";
  var V = {};
  function isArr(a) { return Array.isArray(a); }
  function lb(a) { return (a && typeof a.__lb === "number") ? a.__lb : 0; }
  function setLb(a, lo) { Object.defineProperty(a, "__lb", { value: lo, writable: true, enumerable: false }); return a; }
  function str(v) { return (v === undefined || v === null) ? "" : String(v); }
  function num(v) {
    if (v === undefined || v === null || v === "") return 0;
    if (typeof v === "boolean") return v ? -1 : 0;
    if (v instanceof Date) return V.CDbl(v);
    var n = Number(v);
    if (isNaN(n)) throw new Error("类型不匹配：" + v);
    return n;
  }

  // ---- 数组：保留 VBA 的下标（Dim a(1 To 10) → 长度 11，a[1]..a[10]）----
  function mk(dims, k) {
    var lo = dims[k][0], hi = dims[k][1], a = new Array(hi + 1);
    for (var i = 0; i <= hi; i++) a[i] = (k + 1 < dims.length && i >= lo) ? mk(dims, k + 1) : undefined;
    return setLb(a, lo);
  }
  function norm(args) {
    return Array.prototype.map.call(args, function (d) { return isArr(d) ? [d[0], d[1]] : [0, d]; });
  }
  V.dim = function () { return mk(norm(arguments), 0); };
  V.redim = function (old, preserve) {
    var dims = norm(Array.prototype.slice.call(arguments, 2)), a = mk(dims, 0);
    if (preserve && isArr(old)) {
      (function cp(src, dst) {
        for (var i = lb(dst); i < dst.length && i < src.length; i++) {
          if (isArr(src[i]) && isArr(dst[i])) cp(src[i], dst[i]); else dst[i] = src[i];
        }
      })(old, a);
    }
    return a;
  };
  function dimAt(a, d) { var x = a; for (var k = 1; k < (d || 1); k++) x = x[lb(x)]; if (!isArr(x)) throw new Error("下标越界"); return x; }
  V.UBound = function (a, d) { return dimAt(a, d).length - 1; };
  V.LBound = function (a, d) { return lb(dimAt(a, d)); };
  // 一片单元格的值 → 从 1 开始的二维数组（和 VBA 的 Range.Value 一样用 a[行][列]）
  V.from2D = function (v) {
    if (!isArr(v)) return v;
    var rows = isArr(v[0]) ? v : [v], out = setLb([undefined], 1);
    for (var r = 0; r < rows.length; r++) out.push(setLb([undefined].concat(rows[r]), 1));
    return out;
  };
  // 从 1（或 0）开始的数组 → 写回单元格用的二维数组
  V.to2D = function (a) {
    if (!isArr(a)) return a;
    var rows = a.slice(lb(a));
    if (!rows.length || !isArr(rows[0])) return [rows];
    return rows.map(function (r) { return isArr(r) ? r.slice(lb(r)) : [r]; });
  };
  // For Each：数组（按 VBA 的顺序，二维按列）、集合、字典、WPS 对象集合都能用
  V.each = function (c) {
    if (c === undefined || c === null) return [];
    if (isArr(c)) {
      var body = c.slice(lb(c));
      if (body.length && isArr(body[0])) {
        var out = [], first = body[0], c0 = lb(first);
        for (var j = c0; j < first.length; j++) for (var i = 0; i < body.length; i++) out.push(body[i][j]);
        return out;
      }
      return body;
    }
    if (c instanceof Dictionary) return c.Keys();
    if (c instanceof Collection) return c._items.slice();
    if (typeof c.Count !== "undefined" && typeof c.Item === "function") {
      var n = typeof c.Count === "function" ? c.Count() : c.Count, res = [];
      for (var k = 1; k <= n; k++) res.push(c.Item(k));
      return res;
    }
    if (typeof c[Symbol.iterator] === "function") return Array.from(c);
    return [c];
  };

  // ---- 字符串（下标从 1 开始）----
  V.Len = function (s) { return str(s).length; };
  V.Left = function (s, n) { return str(s).substring(0, Math.max(0, n)); };
  V.Right = function (s, n) { s = str(s); return n <= 0 ? "" : s.substring(Math.max(0, s.length - n)); };
  V.Mid = function (s, start, n) { s = str(s); return n === undefined ? s.substring(start - 1) : s.substr(start - 1, Math.max(0, n)); };
  V.InStr = function (a, b, c, cmp) {
    var start = 1, s1 = a, s2 = b;
    if (typeof a === "number" && c !== undefined) { start = a; s1 = b; s2 = c; } else { cmp = c; }
    s1 = str(s1); s2 = str(s2);
    if (cmp === 1) { s1 = s1.toLowerCase(); s2 = s2.toLowerCase(); }
    if (start > s1.length && s2 !== "") return 0;
    return s1.indexOf(s2, start - 1) + 1;
  };
  V.InStrRev = function (s, f, start, cmp) {
    s = str(s); f = str(f);
    if (cmp === 1) { s = s.toLowerCase(); f = f.toLowerCase(); }
    var from = (start === undefined || start === -1) ? s.length : start - 1;
    return s.lastIndexOf(f, from) + 1;
  };
  V.Trim = function (s) { return str(s).replace(/^ +| +$/g, ""); };
  V.LTrim = function (s) { return str(s).replace(/^ +/, ""); };
  V.RTrim = function (s) { return str(s).replace(/ +$/, ""); };
  V.UCase = function (s) { return str(s).toUpperCase(); };
  V.LCase = function (s) { return str(s).toLowerCase(); };
  V.Replace = function (s, f, r, start, count, cmp) {
    s = str(s); f = str(f); r = str(r);
    if (start && start > 1) s = s.substring(start - 1);
    if (f === "") return s;
    var out = "", i = 0, done = 0, hay = cmp === 1 ? s.toLowerCase() : s, nd = cmp === 1 ? f.toLowerCase() : f;
    while (true) {
      var k = (count === undefined || count < 0 || done < count) ? hay.indexOf(nd, i) : -1;
      if (k < 0) { out += s.substring(i); break; }
      out += s.substring(i, k) + r; i = k + f.length; done++;
    }
    return out;
  };
  V.Split = function (s, d, limit) {
    s = str(s); if (s === "") return [];
    var parts = s.split(d === undefined ? " " : d);
    if (limit !== undefined && limit > 0 && parts.length > limit) parts = parts.slice(0, limit - 1).concat(parts.slice(limit - 1).join(d));
    return parts;
  };
  V.Join = function (a, d) { return (isArr(a) ? a.slice(lb(a)) : []).map(str).join(d === undefined ? " " : d); };
  V.StrComp = function (a, b, cmp) { a = str(a); b = str(b); if (cmp === 1) { a = a.toLowerCase(); b = b.toLowerCase(); } return a < b ? -1 : a > b ? 1 : 0; };
  V.StrReverse = function (s) { return str(s).split("").reverse().join(""); };
  V.Space = function (n) { return new Array(Math.max(0, n) + 1).join(" "); };
  V.String = function (n, ch) { ch = typeof ch === "number" ? String.fromCharCode(ch) : str(ch).charAt(0); return new Array(Math.max(0, n) + 1).join(ch); };
  V.Asc = function (s) { s = str(s); if (!s) throw new Error("Asc 的参数是空字符串"); return s.charCodeAt(0); };
  V.AscW = V.Asc;
  V.Hex = function (n) { return Math.round(num(n)).toString(16).toUpperCase(); };
  V.Oct = function (n) { return Math.round(num(n)).toString(8); };
  V.Filter = function (a, f, inc) { return a.slice(lb(a)).filter(function (x) { return (str(x).indexOf(f) >= 0) === (inc !== false); }); };
  V.MonthName = function (m) { return m + "月"; };

  // ---- 转换与判断 ----
  V.CStr = function (v) {
    if (v === undefined || v === null) return "";
    if (typeof v === "boolean") return v ? "True" : "False";
    if (typeof v === "number") return String(Number(v.toPrecision(15)));
    if (v instanceof Date) return V.Format(v, (v.getHours() || v.getMinutes() || v.getSeconds()) ? "yyyy/m/d h:nn:ss" : "yyyy/m/d");
    return String(v);
  };
  V.Round = function (x, d) {
    x = num(x); d = d || 0;
    var m = Math.pow(10, d), v = x * m, f = Math.floor(v), diff = v - f;
    var r = Math.abs(diff - 0.5) < 1e-9 ? (f % 2 === 0 ? f : f + 1) : Math.round(v);
    return r / m;
  };
  V.CLng = function (x) { return V.Round(num(x), 0); };
  V.CInt = V.CLng;
  V.CByte = V.CLng;
  V.CBool = function (x) { if (typeof x === "string") { var t = x.trim().toLowerCase(); if (t === "true") return true; if (t === "false") return false; } return num(x) !== 0; };
  V.CVar = function (x) { return x; };
  V.Nz = function (x, d) { return (x === null || x === undefined) ? (d === undefined ? "" : d) : x; };
  V.Val = function (s) {
    s = str(s).replace(/[ \t\r\n]/g, "");
    var m = /^&[hH]([0-9a-fA-F]+)/.exec(s); if (m) return parseInt(m[1], 16);
    m = /^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?/.exec(s);
    return m ? Number(m[0].replace(/[dD]/, "e")) : 0;
  };
  V.IsNumeric = function (v) {
    if (v === undefined || typeof v === "number" || typeof v === "boolean") return true;
    if (v === null || v instanceof Date) return false;
    var s = String(v).trim(); return s !== "" && !isNaN(Number(s.replace(/,/g, "")));
  };
  // 单元格的空值在 JSA 里可能是 undefined/null/空字符串，这里都当成“空”
  V.isBlank = function (v) { return v === undefined || v === null || v === ""; };
  V.IsEmpty = V.isBlank;
  V.IsNull = function (v) { return v === null; };
  V.IsObject = function (v) { return v !== null && typeof v === "object" && !isArr(v) && !(v instanceof Date); };
  V.TypeName = function (v) {
    if (v === undefined) return "Empty"; if (v === null) return "Null";
    if (typeof v === "string") return "String"; if (typeof v === "boolean") return "Boolean";
    if (typeof v === "number") return Number.isInteger(v) ? "Long" : "Double";
    if (v instanceof Date) return "Date"; if (isArr(v)) return "Variant()";
    return (v.constructor && v.constructor.name) || "Object";
  };
  V.Xor = function (a, b) { return Boolean(a) !== Boolean(b); };
  V.Eqv = function (a, b) { return Boolean(a) === Boolean(b); };
  V.Imp = function (a, b) { return !a || Boolean(b); };
  V.errNumber = function (e) { return (e && typeof e.number === "number") ? e.number : (e ? 1 : 0); };

  // ---- 日期（单元格里的日期可能是序号数字，也可能是 Date，按实测再调）----
  function toDate(d) {
    if (d instanceof Date) return d;
    if (typeof d === "number") {   // 日期序号：按本地时间的年月日时分秒来算，避开 1899 年的历史时区偏差
      var u = new Date(Date.UTC(1899, 11, 30) + Math.round(d * 86400000));
      return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds(), u.getUTCMilliseconds());
    }
    if (d === undefined || d === null || d === "") return new Date(1899, 11, 30);
    var s = String(d).trim().replace(/年|月/g, "/").replace(/日/g, "").replace(/-/g, "/");
    var t = new Date(s); if (isNaN(t.getTime())) throw new Error("不是日期：" + d); return t;
  }
  V.CDate = toDate;
  V.DateValue = function (d) { var t = toDate(d); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); };
  V.TimeValue = function (s) { var m = /(\d{1,2}):(\d{2})(?::(\d{2}))?/.exec(str(s)); if (!m) throw new Error("不是时间：" + s); return V.TimeSerial(+m[1], +m[2], +(m[3] || 0)); };
  V.CDbl = function (d) {
    if (typeof d === "number") return d;
    var t = toDate(d);
    return (Date.UTC(t.getFullYear(), t.getMonth(), t.getDate(), t.getHours(), t.getMinutes(), t.getSeconds(), t.getMilliseconds()) - Date.UTC(1899, 11, 30)) / 86400000;
  };
  // VBA 里日期 ± 数字 = 日期（单位是天），日期 - 日期 = 相差天数
  V.datePlus = function (a, b) { return toDate(V.CDbl(a) + V.CDbl(b)); };
  V.dateMinus = function (a, b) {
    if ((a instanceof Date) && (b instanceof Date)) return V.CDbl(a) - V.CDbl(b);
    return toDate(V.CDbl(a) - V.CDbl(b));
  };
  V.IsDate = function (v) { if (v instanceof Date) return true; if (typeof v !== "string" || !v.trim()) return false; try { toDate(v); return true; } catch (e) { return false; } };
  V.Date = function () { var n = new Date(); return new Date(n.getFullYear(), n.getMonth(), n.getDate()); };
  V.Time = function () { var n = new Date(); return V.TimeSerial(n.getHours(), n.getMinutes(), n.getSeconds()); };
  V.Timer = function () { var n = new Date(); return n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds() + n.getMilliseconds() / 1000; };
  V.Year = function (d) { return toDate(d).getFullYear(); };
  V.Month = function (d) { return toDate(d).getMonth() + 1; };
  V.Day = function (d) { return toDate(d).getDate(); };
  V.Hour = function (d) { return toDate(d).getHours(); };
  V.Minute = function (d) { return toDate(d).getMinutes(); };
  V.Second = function (d) { return toDate(d).getSeconds(); };
  V.Weekday = function (d, first) { first = first || 1; return ((toDate(d).getDay() + 1 - first + 7) % 7) + 1; };
  V.DateSerial = function (y, m, d) { return new Date(y, m - 1, d); };
  V.TimeSerial = function (h, m, s) { return toDate((h * 3600 + m * 60 + s) / 86400); };
  V.DateAdd = function (iv, n, d) {
    var t = new Date(toDate(d).getTime()); iv = String(iv).toLowerCase();
    if (iv === "yyyy" || iv === "q" || iv === "m") {
      // 月末对齐：1 月 31 日加一个月是 2 月最后一天（和 VBA 一样），不是 3 月初
      var add = iv === "yyyy" ? 12 * n : iv === "q" ? 3 * n : n, day = t.getDate();
      t.setDate(1); t.setMonth(t.getMonth() + add);
      t.setDate(Math.min(day, new Date(t.getFullYear(), t.getMonth() + 1, 0).getDate()));
    }
    else if (iv === "d" || iv === "y" || iv === "w") t.setDate(t.getDate() + n);
    else if (iv === "ww") t.setDate(t.getDate() + 7 * n);
    else if (iv === "h") t.setTime(t.getTime() + n * 3600000);
    else if (iv === "n") t.setTime(t.getTime() + n * 60000);
    else if (iv === "s") t.setTime(t.getTime() + n * 1000);
    else throw new Error("DateAdd 不认识的间隔：" + iv);
    return t;
  };
  V.DateDiff = function (iv, d1, d2) {
    var a = toDate(d1), b = toDate(d2); iv = String(iv).toLowerCase();
    var day = function (x) { return Date.UTC(x.getFullYear(), x.getMonth(), x.getDate()) / 86400000; };
    if (iv === "yyyy") return b.getFullYear() - a.getFullYear();
    if (iv === "q") return Math.floor(b.getMonth() / 3) - Math.floor(a.getMonth() / 3) + 4 * (b.getFullYear() - a.getFullYear());
    if (iv === "m") return (b.getFullYear() - a.getFullYear()) * 12 + b.getMonth() - a.getMonth();
    if (iv === "d" || iv === "y") return day(b) - day(a);
    if (iv === "w" || iv === "ww") return Math.trunc((day(b) - day(a)) / 7);
    var ms = b.getTime() - a.getTime();
    if (iv === "h") return Math.trunc(ms / 3600000);
    if (iv === "n") return Math.trunc(ms / 60000);
    if (iv === "s") return Math.trunc(ms / 1000);
    throw new Error("DateDiff 不认识的间隔：" + iv);
  };

  // ---- Format：只支持常见格式，其余照原样返回并提示 ----
  function pad(n, w) { n = String(n); while (n.length < w) n = "0" + n; return n; }
  function fmtDate(d, f) {
    var toks = [], i = 0, k;
    while (i < f.length) {
      var m = /^(yyyy|yy|mmmm|mmm|mm|m|dd|d|hh|h|nn|n|ss|s)/i.exec(f.substring(i));
      if (m) { toks.push({ t: m[1].toLowerCase() }); i += m[1].length; } else { toks.push({ lit: f.charAt(i) }); i++; }
    }
    // m/mm 紧跟在 h 后面、或后面紧接着 s 时，是“分钟”
    for (k = 0; k < toks.length; k++) {
      if (toks[k].t !== "m" && toks[k].t !== "mm") continue;
      var prev = null, next = null, p, q;
      for (p = k - 1; p >= 0; p--) if (toks[p].t) { prev = toks[p].t; break; }
      for (q = k + 1; q < toks.length; q++) if (toks[q].t) { next = toks[q].t; break; }
      if (prev === "h" || prev === "hh" || next === "s" || next === "ss") toks[k].t = toks[k].t === "m" ? "n" : "nn";
    }
    return toks.map(function (x) {
      switch (x.t) {
        case "yyyy": return String(d.getFullYear());
        case "yy": return pad(d.getFullYear() % 100, 2);
        case "mmmm": case "mmm": return (d.getMonth() + 1) + "月";
        case "mm": return pad(d.getMonth() + 1, 2);
        case "m": return String(d.getMonth() + 1);
        case "dd": return pad(d.getDate(), 2);
        case "d": return String(d.getDate());
        case "hh": return pad(d.getHours(), 2);
        case "h": return String(d.getHours());
        case "nn": return pad(d.getMinutes(), 2);
        case "n": return String(d.getMinutes());
        case "ss": return pad(d.getSeconds(), 2);
        case "s": return String(d.getSeconds());
        default: return x.lit;
      }
    }).join("");
  }
  function fmtNum(x, f) {
    var pct = f.indexOf("%") >= 0, body = f.replace(/[%"]/g, "");
    var dot = body.indexOf("."), dec = dot >= 0 ? body.substring(dot + 1).replace(/[^0#]/g, "").length : 0;
    if (pct) x = x * 100;
    var s = V.Round(x, dec).toFixed(dec);
    if (body.indexOf(",") >= 0) { var p = s.split("."); p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ","); s = p.join("."); }
    var optional = dot >= 0 ? body.substring(dot + 1).replace(/[^0#]/g, "") : "";
    if (optional.indexOf("#") >= 0 && s.indexOf(".") >= 0) { s = s.replace(/0+$/, ""); if (s.slice(-1) === ".") s = s.slice(0, -1); }
    return s + (pct ? "%" : "");
  }
  V.Format = function (v, f) {
    if (f === undefined || f === "") return V.CStr(v);
    var lf = String(f).toLowerCase();
    if (lf === "general number") return V.CStr(num(v));
    if (lf === "fixed") return fmtNum(num(v), "0.00");
    if (lf === "standard") return fmtNum(num(v), "#,##0.00");
    if (lf === "percent") return fmtNum(num(v), "0.00%");
    if (lf === "short date") return fmtDate(toDate(v), "yyyy/m/d");
    if (lf === "long date") return fmtDate(toDate(v), "yyyy年m月d日");
    if (lf === "@") return V.CStr(v);
    if (/[yd]|hh|nn|ss/i.test(f) && !/^[#0,.%]+$/.test(f)) return fmtDate(toDate(v), String(f));
    if (/^[#0,.%"]+$/.test(f)) return fmtNum(num(v), f);
    throw new Error("vbx.Format 不支持这个格式，请手工改写：" + f);
  };

  // ---- Like ----
  V.Like = function (s, p) {
    var re = "", i = 0; p = str(p);
    while (i < p.length) {
      var c = p.charAt(i);
      if (c === "*") re += "[\\s\\S]*";
      else if (c === "?") re += "[\\s\\S]";
      else if (c === "#") re += "\\d";
      else if (c === "[") {
        var j = p.indexOf("]", i); if (j < 0) throw new Error("Like 模式串缺 ]");
        var cls = p.substring(i + 1, j); if (cls.charAt(0) === "!") cls = "^" + cls.substring(1);
        re += "[" + cls.replace(/\\/g, "\\\\") + "]"; i = j;
      } else re += c.replace(/[.*+?^${}()|[\]\\\/]/g, "\\$&");
      i++;
    }
    return new RegExp("^" + re + "$").test(str(s));
  };

  // ---- Collection / Dictionary / RegExp ----
  function Collection() { this._items = []; this._keys = []; }
  Collection.prototype.Add = function (item, key, before, after) {
    var pos = this._items.length;
    if (before !== undefined) pos = this._index(before);
    else if (after !== undefined) pos = this._index(after) + 1;
    if (key !== undefined) { key = String(key).toLowerCase(); if (this._keys.indexOf(key) >= 0) throw new Error("集合里已经有这个关键字：" + key); }
    this._items.splice(pos, 0, item); this._keys.splice(pos, 0, key === undefined ? null : key);
  };
  Collection.prototype._index = function (k) {
    if (typeof k === "number") { if (k < 1 || k > this._items.length) throw new Error("下标越界"); return k - 1; }
    var i = this._keys.indexOf(String(k).toLowerCase()); if (i < 0) throw new Error("集合里没有这个关键字：" + k); return i;
  };
  Collection.prototype.Item = function (k) { return this._items[this._index(k)]; };
  Collection.prototype.Remove = function (k) { var i = this._index(k); this._items.splice(i, 1); this._keys.splice(i, 1); };
  Object.defineProperty(Collection.prototype, "Count", { get: function () { return this._items.length; } });

  function Dictionary() { this._m = new Map(); this.CompareMode = 0; }
  Dictionary.prototype._k = function (k) { return (this.CompareMode === 1 && typeof k === "string") ? k.toLowerCase() : k; };
  Dictionary.prototype.Add = function (k, v) {
    var kk = this._k(k); if (this._m.has(kk)) throw new Error("字典里已经有这个关键字：" + k); this._m.set(kk, [k, v]);
  };
  Dictionary.prototype.Exists = function (k) { return this._m.has(this._k(k)); };
  // VBA 里读一个不存在的键会自动加上这个键（值为空），这里照做
  Dictionary.prototype.Item = function (k) { var kk = this._k(k); if (!this._m.has(kk)) this._m.set(kk, [k, undefined]); return this._m.get(kk)[1]; };
  Dictionary.prototype.setItem = function (k, v) { var kk = this._k(k), old = this._m.get(kk); this._m.set(kk, [old ? old[0] : k, v]); };
  Dictionary.prototype.Remove = function (k) { var kk = this._k(k); if (!this._m.has(kk)) throw new Error("字典里没有这个关键字：" + k); this._m.delete(kk); };
  Dictionary.prototype.RemoveAll = function () { this._m.clear(); };
  Dictionary.prototype.Keys = function () { return Array.from(this._m.values()).map(function (p) { return p[0]; }); };
  Dictionary.prototype.Items = function () { return Array.from(this._m.values()).map(function (p) { return p[1]; }); };
  Object.defineProperty(Dictionary.prototype, "Count", { get: function () { return this._m.size; } });

  function RegExpV() { this.Pattern = ""; this.Global = false; this.IgnoreCase = false; this.MultiLine = false; }
  RegExpV.prototype._re = function (g) { return new RegExp(this.Pattern, (g ? "g" : "") + (this.IgnoreCase ? "i" : "") + (this.MultiLine ? "m" : "")); };
  RegExpV.prototype.Test = function (s) { return this._re(false).test(str(s)); };
  RegExpV.prototype.Replace = function (s, r) { return str(s).replace(this._re(this.Global), str(r)); };
  RegExpV.prototype.Execute = function (s) {
    s = str(s); var re = this._re(true), out = [], m;
    while ((m = re.exec(s)) !== null) {
      out.push(match(m)); if (m[0] === "") re.lastIndex++; if (!this.Global) break;
    }
    out.Item = function (i) { return out[i]; };
    Object.defineProperty(out, "Count", { get: function () { return out.length; } });
    return out;
  };
  function match(m) {
    var subs = m.slice(1);
    var sm = function (i) { return subs[i]; };
    sm.Count = subs.length;
    return { Value: function () { return m[0]; }, FirstIndex: m.index, Length: m[0].length, SubMatches: sm,
             toString: function () { return m[0]; } };
  }
  V.Collection = Collection;
  V.Dictionary = Dictionary;
  V.RegExp = RegExpV;
  return V;
})();
