/* =========================================================================
 * 非油盘点在线网页 · 核心计算逻辑（纯函数，无 DOM 依赖）
 * 口径（用户钦定）：
 *   理论库存 = 期初 + 购进 − 销售
 *   期初：站点录入（11/26 盘点日 = 财务月切入点）
 *   销售：非油流水，区间 [期初日, 出表日]，出表日 = 流水最大日期
 *   购进：服务集团 + 其他单位购进表，同区间
 *   RC-3 去重：键=(油站, 子订单编号, 商品条码)，取首行数量（实付不重复）
 * ========================================================================= */
(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  root.PDCore = api;
})(typeof window !== "undefined" ? window : globalThis, function () {
  "use strict";

  // ---------- 工具 ----------
  function normKey(s) { return String(s == null ? "" : s).trim(); }

  function barcode(v) {
    if (v == null) return "";
    var s = String(v).trim();
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, "");       // 6957204316038.0
    if (/^\d+\.\d+$/.test(s) && parseFloat(s) === Math.round(parseFloat(s))) {
      s = String(Math.round(parseFloat(s)));
    }
    return s;
  }

  function num(v) {
    if (v == null || v === "") return 0;
    if (typeof v === "number") return isFinite(v) ? v : 0;
    var s = String(v).replace(/[,，\s]/g, "");
    var n = parseFloat(s);
    return isFinite(n) ? n : 0;
  }

  function round(v, d) {
    var p = Math.pow(10, d == null ? 2 : d);
    return Math.round((v + Number.EPSILON) * p) / p;
  }

  // 把 SheetJS worksheet 转成 ["cell",...] 二维数组
  function sheetToRows(ws, XLSX) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: false, cellDates: true });
  }

  // 找表头行：关键字命中最多的一行（坑-E 铁律）
  function findHeaderRow(rows, keywords, scanLimit) {
    var lim = Math.min(rows.length, scanLimit || 30);
    var best = -1, bestHit = 0;
    for (var r = 0; r < lim; r++) {
      var line = rows[r].map(function (x) { return normKey(x); }).join("\u0001");
      var hit = 0;
      keywords.forEach(function (k) { if (line.indexOf(k) >= 0) hit++; });
      if (hit > bestHit) { bestHit = hit; best = r; }
    }
    return { row: best, hit: bestHit };
  }

  function colIndex(headerRow, candidates) {
    // 精确优先，其次包含
    for (var i = 0; i < candidates.length; i++) {
      var idx = headerRow.indexOf(candidates[i]);
      if (idx >= 0) return idx;
    }
    for (var i = 0; i < headerRow.length; i++) {
      var h = headerRow[i];
      for (var j = 0; j < candidates.length; j++) {
        if (candidates[j] && h.indexOf(candidates[j]) >= 0) return i;
      }
    }
    return -1;
  }

  function cellAt(row, idx) { return idx >= 0 && idx < row.length ? row[idx] : ""; }

  // 日期归一：返回 'YYYY-MM-DD' 或 ''（无法解析）
  function dateOnly(v) {
    if (v == null || v === "") return "";
    if (v instanceof Date && !isNaN(v.getTime())) {
      return v.getFullYear() + "-" + String(v.getMonth() + 1).padStart(2, "0") + "-" + String(v.getDate()).padStart(2, "0");
    }
    var s = String(v).trim();
    var m = s.match(/(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/);
    if (m) return m[1] + "-" + m[2].padStart(2, "0") + "-" + m[3].padStart(2, "0");
    // Excel 序列日期 SheetJS raw:false 一般已转字符串，兜底不处理
    return "";
  }

  // 站点名归一：完整名 -> 简称（秦岭服务区加油站西站（高速）-> 秦岭西）
  function siteShort(name, sites) {
    var s = normKey(name);
    if (!s) return "";
    // 直接命中简称
    for (var i = 0; i < sites.length; i++) {
      if (s === sites[i].short) return sites[i].short;
    }
    // 完整名命中
    for (var i = 0; i < sites.length; i++) {
      if (s === sites[i].full) return sites[i].short;
    }
    // 路名 + 方向 模糊
    for (var i = 0; i < sites.length; i++) {
      var sh = sites[i].short;
      var base = sh.replace(/[东西南北]$/, "");
      var dir = sh.slice(-1);
      if (s.indexOf(base) >= 0 && s.indexOf(dir + "站") >= 0) return sh;
    }
    return "";
  }

  // ---------- 流水解析 ----------
  var FLOW_KEYS = ["销售时间", "子订单编号", "商品条码", "商品名称", "数量", "油站", "客户实付金额"];
  function parseFlowSheets(worksheets, XLSX, sites) {
    var out = [];
    worksheets.forEach(function (ws) {
      var rows = sheetToRows(ws, XLSX);
      var hr = findHeaderRow(rows, FLOW_KEYS);
      if (hr.row < 0 || hr.hit < 3) return;
      var head = rows[hr.row].map(normKey);
      var cTime = colIndex(head, ["销售时间", "交易时间", "时间"]);
      var cOrder = colIndex(head, ["子订单编号", "订单编号"]);
      var cBar = colIndex(head, ["商品条码", "条码"]);
      var cName = colIndex(head, ["商品名称", "名称"]);
      var cCat = colIndex(head, ["商品中类", "中类", "品类"]);
      var cQty = colIndex(head, ["数量"]);
      var cPay = colIndex(head, ["客户实付金额", "实付金额"]);
      var cSite = colIndex(head, ["油站", "加油站", "门店"]);
      var cCost = colIndex(head, ["成本单价"]);
      for (var r = hr.row + 1; r < rows.length; r++) {
        var row = rows[r];
        var bar = barcode(cellAt(row, cBar));
        var site = siteShort(cellAt(row, cSite), sites);
        var dt = dateOnly(cellAt(row, cTime));
        if (!bar || !site || !dt) continue;                 // 剔除合计行/空行/无效行
        if (bar.length > 20) continue;
        out.push({
          site: site,
          date: dt,
          order: normKey(cellAt(row, cOrder)),
          barcode: bar,
          name: normKey(cellAt(row, cName)),
          cat: normKey(cellAt(row, cCat)),
          qty: num(cellAt(row, cQty)),
          pay: num(cellAt(row, cPay)),
          cost: num(cellAt(row, cCost))
        });
      }
    });
    return out;
  }

  // RC-3 去重：键=(油站,子订单编号,条码)，取首行；同键实付累加保留（仅数量取首行）
  function dedupRC3(rows) {
    var seen = Object.create(null);
    var out = [];
    rows.forEach(function (x) {
      var k = x.site + "|" + x.order + "|" + x.barcode;
      if (!x.order) { out.push(x); return; }         // 无子订单号，不去重
      if (seen[k]) return;                            // 同键只取首行数量
      seen[k] = true;
      out.push(x);
    });
    return out;
  }

  // 按财务月区间过滤：date in [startDate, endDate]
  function filterRange(rows, startDate, endDate) {
    return rows.filter(function (x) {
      if (startDate && x.date < startDate) return false;
      if (endDate && x.date > endDate) return false;
      return true;
    });
  }

  function maxDate(rows) {
    var m = "";
    rows.forEach(function (x) { if (x.date && x.date > m) m = x.date; });
    return m;
  }

  // ---------- 购进解析 ----------
  var PUR_KEYS = ["商品条码", "商品数量", "加油站"];
  function parsePurchaseSheets(worksheets, XLSX, sites) {
    var out = [];
    worksheets.forEach(function (ws) {
      var rows = sheetToRows(ws, XLSX);
      var hr = findHeaderRow(rows, PUR_KEYS);
      // 兼容不同模板：只要能找到条码+数量+站点列即可
      var head = hr.row >= 0 ? rows[hr.row].map(normKey) : [];
      var cBar = colIndex(head, ["商品条码", "条码", "商品编码"]);
      var cQty = colIndex(head, ["商品数量", "数量", "入库数量"]);
      var cSite = colIndex(head, ["加油站", "油站", "库存门店", "门店"]);
      var cName = colIndex(head, ["商品名称", "名称"]);
      var cTime = colIndex(head, ["业务时间", "会计期间", "日期", "入库时间"]);
      if (cBar < 0 || cQty < 0) return;
      var start = hr.row >= 0 ? hr.row + 1 : 0;
      for (var r = start; r < rows.length; r++) {
        var row = rows[r];
        var bar = barcode(cellAt(row, cBar));
        if (!bar || bar.length > 20) continue;
        var site = cSite >= 0 ? siteShort(cellAt(row, cSite), sites) : "";
        var qty = num(cellAt(row, cQty));
        if (!qty) continue;
        out.push({
          site: site,
          barcode: bar,
          name: normKey(cellAt(row, cName)),
          qty: qty,
          date: cTime >= 0 ? dateOnly(cellAt(row, cTime)) : ""
        });
      }
    });
    return out;
  }

  // ---------- 期初库存表解析（各站基础库存导入表.xlsx 格式）----------
  function parseOpeningSheet(ws, XLSX, siteShortName) {
    var rows = sheetToRows(ws, XLSX);
    // 表头: 序号/分类/品名/条码/规格/成本单价/期初库存数量/备注
    var hr = findHeaderRow(rows, ["条码", "期初库存数量", "成本单价"]);
    var out = {};
    if (hr.row < 0) return out;
    var head = rows[hr.row].map(normKey);
    var cBar = colIndex(head, ["条码", "商品条码"]);
    var cQty = colIndex(head, ["期初库存数量", "期初库存", "期初数量", "实盘数量"]);
    if (cBar < 0) return out;
    for (var r = hr.row + 1; r < rows.length; r++) {
      var row = rows[r];
      var bar = barcode(cellAt(row, cBar));
      if (!bar) continue;
      out[bar] = cQty >= 0 ? num(cellAt(row, cQty)) : 0;
    }
    return out;
  }

  // ---------- 库存计算 ----------
  // opening/skuMaster: {barcode: qty}; sales/purchase: [{barcode, qty}]
  function computeStock(skuMaster, opening, purchase, sales, actual) {
    var agg = function (arr) {
      var m = Object.create(null);
      (arr || []).forEach(function (x) { m[x.barcode] = (m[x.barcode] || 0) + num(x.qty); });
      return m;
    };
    var pm = agg(purchase), sm = agg(sales);
    var rows = [];
    Object.keys(skuMaster).forEach(function (bar) {
      var meta = skuMaster[bar];
      var op = num(opening[bar]);
      var pu = num(pm[bar]);
      var sa = num(sm[bar]);
      var theory = op + pu - sa;
      var act = actual && actual[bar] != null && actual[bar] !== "" ? num(actual[bar]) : null;
      var diff = act == null ? null : act - theory;
      var diffAmt = diff == null ? null : round(diff * num(meta.cost), 2);
      rows.push({
        barcode: bar,
        cat: meta.cat || "",
        name: meta.name || "",
        spec: meta.spec || "",
        cost: num(meta.cost),
        opening: op,
        purchase: pu,
        sales: sa,
        theory: theory,
        actual: act,
        diff: diff,
        diffAmt: diffAmt
      });
    });
    // 把有销售/购进/期初但不在主数据的条码也列出（避免漏项）
    var extra = Object.create(null);
    [opening, pm, sm, actual || {}].forEach(function (m) {
      Object.keys(m || {}).forEach(function (b) { if (!(b in skuMaster)) extra[b] = true; });
    });
    Object.keys(extra).forEach(function (bar) {
      var op = num(opening[bar]), pu = num(pm[bar]), sa = num(sm[bar]);
      var act = actual && actual[bar] != null && actual[bar] !== "" ? num(actual[bar]) : null;
      var diff = act == null ? null : act - (op + pu - sa);
      rows.push({
        barcode: bar, cat: "未在主数据", name: "", spec: "", cost: 0,
        opening: op, purchase: pu, sales: sa, theory: op + pu - sa,
        actual: act, diff: diff, diffAmt: diff == null ? null : round(diff * 0, 2)
      });
    });
    return rows;
  }

  function summarize(rows) {
    var s = {
      sku: rows.length,
      opening: 0, purchase: 0, sales: 0, theory: 0, actual: 0, diff: 0, diffAmt: 0,
      actualFilled: 0
    };
    rows.forEach(function (r) {
      s.opening += r.opening; s.purchase += r.purchase; s.sales += r.sales; s.theory += r.theory;
      if (r.actual != null) { s.actual += r.actual; s.actualFilled++; }
      if (r.diff != null) { s.diff += r.diff; s.diffAmt += r.diffAmt; }
    });
    s.opening = round(s.opening, 0); s.purchase = round(s.purchase, 0);
    s.sales = round(s.sales, 0); s.theory = round(s.theory, 0);
    s.actual = round(s.actual, 0); s.diff = round(s.diff, 0);
    s.diffAmt = round(s.diffAmt, 2);
    return s;
  }

  return {
    barcode: barcode, num: num, round: round, dateOnly: dateOnly,
    siteShort: siteShort, sheetToRows: sheetToRows, findHeaderRow: findHeaderRow,
    parseFlowSheets: parseFlowSheets, dedupRC3: dedupRC3, filterRange: filterRange,
    maxDate: maxDate, parsePurchaseSheets: parsePurchaseSheets,
    parseOpeningSheet: parseOpeningSheet, computeStock: computeStock, summarize: summarize
  };
});
