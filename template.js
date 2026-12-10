/* 非油商品年度盘点表 · v5 模板共享模块
 * 打印(HTML) 与 导出(xlsx-js-style) 共用同一套结构与口径，严格复刻
 * 非油年度盘点表_样板_秦岭西站_v5.xlsx
 *
 * 主表锚点：R1标题 R2副标题 R3信息1 R4信息2 R5空 R6汇总标题 R7/R8汇总
 *          R9空 R10签字标题 R11签字表头 R12..R17签字6行
 * 附表锚点：R1标题 R2副标题 R3信息 R4表头 R5..数据 R(末)合计
 */
(function (root) {
  "use strict";

  var TITLE = "非油商品年度全面盘点表";
  // 8 位 ARGB：xlsx-js-style 传 6 位会写成 00xxxxxx（alpha 丢失），必须带 FF 前缀
  var COLORS = {
    navy: "FF1F3864", ltblue: "FFD9E2F3", dark: "FF1A1A1A", white: "FFFFFFFF",
    grey: "FFF2F2F2", input: "FFFFF2CC", calc: "FFEDEDED", line: "FF7F7F7F",
    red: "FF9C0006", redbg: "FFFFC7CE", green: "FF006100"
  };

  var SIGN = [
    ["1", "盘点执行", "油站"],
    ["2", "实物确认", "计划经营科"],
    ["3", "实物现场监盘", "计划经营科"],
    ["4", "财务监督", "财务"],
    ["5", "财务总监签字", "财务总监"],
    ["6", "分管领导签字", "分管领导"]
  ];
  // v5 明细附表 12 列
  var DET_HEADERS = ["序号", "分类", "商品名称", "条码", "规格", "成本单价(元)", "账面库存", "本月销量", "实盘数量", "差异±", "差异金额(元)", "备注"];
  // v5 主表 6 项汇总
  var SUM_ITEMS = [
    ["SKU 品项数", "sku", "0"], ["账面库存合计", "theory", "0"], ["本月销量合计", "sales", "0"],
    ["实盘数量合计", "actual", "0"], ["数量差异合计", "diff", "0"], ["差异金额合计(元)", "diffAmt", "0.00"]
  ];

  function esc(s) {
    return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) {
      return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c];
    });
  }
  function fmt(v, d) {
    if (v == null || v === "") return "";
    var n = Number(v);
    if (isNaN(n)) return String(v);
    return d === 2 ? n.toFixed(2) : String(Math.round(n));
  }
  function isErr(row, errFlag) {
    return !!errFlag[row.barcode] || (row.diff != null && row.diff !== 0);
  }
  function baseDate(ctx) {
    return ctx.startDate || "";
  }

  // ══════════════════════ 打印 HTML ══════════════════════
  function buildPrintHTML(ctx) {
    var m = ctx.site || {}, s = ctx.sum, rows = ctx.rows;
    var errN = rows.filter(function (r) { return isErr(r, ctx.errFlag); }).length;
    var h = "";

    // ── 主表（A4纵向，6列，对应 v5 A1:F17）──
    h += '<div class="p-main">';
    // 主表列宽合计 100%（原 93%）
    h += '<table class="pm-tbl"><colgroup><col style="width:17%"><col style="width:15%"><col style="width:17%"><col style="width:15%"><col style="width:19%"><col style="width:17%"></colgroup><tbody>';
    // R1 标题（跨6列 深蓝底白字）
    h += '<tr class="pm-title"><td colspan="6">' + TITLE + '</td></tr>';
    // R2 副标题（浅蓝底）
    h += '<tr class="pm-sub"><td colspan="6">盘点基准日：' + esc(baseDate(ctx)) + '　|　财务月口径：上月26日—本月25日</td></tr>';
    // R3 信息1
    h += '<tr class="pm-info"><td colspan="2">油站：' + esc(m.full || m.short) + '</td><td colspan="2">线路：' + esc(m.line || '') + '</td><td colspan="2">盘点批次：年度全面盘点</td></tr>';
    // R4 信息2
    h += '<tr class="pm-info"><td colspan="2">盘点日期：____年__月__日</td><td colspan="2">盘点基准日：' + esc(baseDate(ctx)) + '</td><td colspan="2">明细见：盘点明细附表</td></tr>';
    // R5 空行
    h += '<tr class="pm-gap"><td colspan="6"></td></tr>';
    // R6 汇总标题
    h += '<tr class="pm-sec"><td colspan="6">一、盘点汇总（数据自动引自「盘点明细附表」）</td></tr>';
    // R7/R8 汇总 6 项（每行 标签|数值 ×3）
    for (var r = 0; r < 2; r++) {
      h += '<tr class="pm-sum">';
      for (var k = 0; k < 3; k++) {
        var it = SUM_ITEMS[r * 3 + k];
        h += '<td class="pm-lbl">' + it[0] + '</td><td class="pm-val">' + fmt(s[it[1]], it[2] === "0.00" ? 2 : 0) + '</td>';
      }
      h += '</tr>';
    }
    // R9 空行
    h += '<tr class="pm-gap"><td colspan="6"></td></tr>';
    // R10 签字标题
    h += '<tr class="pm-sec"><td colspan="6">二、签字确认</td></tr>';
    // R11 签字表头：序号|环节|确认方|签字(D:E合并)|日期
    h += '<tr class="pm-sign-h"><td>序号</td><td>环节</td><td>确认方</td><td colspan="2">签字</td><td>日期</td></tr>';
    // R12..R17 签字 6 行（斑马纹，D:E合并）
    SIGN.forEach(function (x, i) {
      h += '<tr class="pm-sign-r' + (i % 2 ? ' zebra' : '') + '"><td>' + x[0] + '</td><td class="pm-left">' + x[1] + '</td><td class="pm-left">' + x[2] +
        '</td><td colspan="2"></td><td>____年__月__日</td></tr>';
    });
    h += '</tbody></table></div>';

    // ── 明细附表（A4横向，12列，对应 v5 明细）──
    h += '<div class="p-sub">';
    // ★ 列宽合计必须=100%（原 110% 会让 table-layout:fixed 下表头/数据行错位）
    // 顺序：序号/分类/商品名称/条码/规格/成本单价/账面库存/本月销量/实盘数量/差异/差异金额/备注
    h += '<table class="pd-tbl"><colgroup>' +
      '<col style="width:4%"><col style="width:7%"><col style="width:20%"><col style="width:13%">' +
      '<col style="width:6%"><col style="width:7%"><col style="width:7%"><col style="width:7%">' +
      '<col style="width:7%"><col style="width:5%"><col style="width:8%"><col style="width:9%">' +
      '</colgroup><thead>';
    // R1 标题
    h += '<tr class="pd-title"><td colspan="12">' + TITLE + ' · 明细附表</td></tr>';
    // R2 副标题
    h += '<tr class="pd-sub"><td colspan="12">盘点基准日：' + esc(baseDate(ctx)) + '　|　财务月口径：上月26日—本月25日　|　出表日：' + esc(ctx.endDate || '') + '</td></tr>';
    // R3 信息（4块）
    h += '<tr class="pd-info"><td colspan="3">油站：' + esc(m.full || m.short) + '</td><td colspan="3">线路：' + esc(m.line || '') +
      '</td><td colspan="3">盘点日期：____年__月__日</td><td colspan="3">共 ' + rows.length + ' 个 SKU · 有误差 ' + errN + ' 项</td></tr>';
    // R4 表头
    h += '<tr class="pd-h">';
    DET_HEADERS.forEach(function (x) { h += '<td>' + x + '</td>'; });
    h += '</tr></thead><tbody>';
    // 数据行：序号/分类/商品名称/条码/规格/成本单价/账面库存/本月销量/实盘数量/差异±/差异金额/备注
    rows.forEach(function (row, i) {
      var err = isErr(row, ctx.errFlag);
      h += '<tr class="pd-r' + (err ? ' p-err' : '') + '">' +
        '<td>' + (i + 1) + '</td>' +
        '<td class="tl">' + esc(row.cat) + '</td>' +
        '<td class="tl">' + esc(row.name) + '</td>' +
        '<td>' + esc(row.barcode) + '</td>' +
        '<td>' + esc(row.spec) + '</td>' +
        '<td>' + fmt(row.cost, 2) + '</td>' +
        '<td>' + fmt(row.theory, 0) + '</td>' +
        '<td>' + fmt(row.sales, 0) + '</td>' +
        '<td>' + fmt(row.actual, 0) + '</td>' +
        '<td>' + fmt(row.diff, 0) + '</td>' +
        '<td>' + fmt(row.diffAmt, 2) + '</td>' +
        '<td>' + (err ? '有误差' : '') + '</td></tr>';
    });
    // 合计行（v5: A:F 合并"合计"，G~K 求和）
    h += '<tr class="pd-total"><td colspan="6">合计</td>' +
      '<td>' + fmt(s.theory, 0) + '</td><td>' + fmt(s.sales, 0) + '</td><td>' + fmt(s.actual, 0) +
      '</td><td>' + fmt(s.diff, 0) + '</td><td>' + fmt(s.diffAmt, 2) + '</td><td></td></tr>';
    h += '</tbody></table></div>';
    return h;
  }

  // ══════════════════════ 导出 Excel（xlsx-js-style）══════════════════════
  function buildWorkbook(ctx, XLSX) {
    var m = ctx.site || {}, s = ctx.sum, rows = ctx.rows;
    var wb = XLSX.utils.book_new();

    // 样式工厂
    // xlsx-js-style 粗体字段是 bold:true（实测 b:true/b:1/b:'true' 均不生效）
    function font(sz, bold, rgb) {
      var f = { name: "微软雅黑", sz: sz, color: { rgb: rgb || COLORS.dark } };
      if (bold) f.bold = true;
      return f;
    }
    function fill(rgb) { return { fill_type: "solid", fgColor: { rgb: rgb }, bgColor: { rgb: rgb } }; }
    var thin = { style: "thin", color: { rgb: COLORS.line } };
    var med = { style: "medium", color: { rgb: COLORS.dark } };
    function border(t, b) { return { left: thin, right: thin, top: t || thin, bottom: b || thin }; }
    function center(wrap) { return { horizontal: "center", vertical: "center", wrapText: !!wrap }; }
    function left(ind) { return { horizontal: "left", vertical: "center", indent: ind || 0 }; }
    function right() { return { horizontal: "right", vertical: "center" }; }
    function cell(v, st, type) { var o = { v: v, t: type || (typeof v === "number" ? "n" : "s") }; if (st) o.s = st; return o; }

    // ── 明细附表（先建，主表汇总引用其锚点）──
    var dws = {}, drow = 0;
    function dset(r, c, v, st, type) { dws[XLSX.utils.encode_cell({ r: r, c: c })] = cell(v, st, type); }
    function dmerge(r1, c1, r2, c2) {
      (dws["!merges"] = dws["!merges"] || []).push({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } });
      // 合并区逐格施样式，保证边框连续（v5 box() 铁律）
      for (var rr = r1; rr <= r2; rr++) for (var cc = c1; cc <= c2; cc++) {
        var key = XLSX.utils.encode_cell({ r: rr, c: cc });
        if (!dws[key]) dws[key] = { t: "s", v: "" };
      }
    }
    var TOTAL_R = 4 + rows.length; // 0-based: R1=0,R2=1,R3=2,R4=3,data=4..,total
    for (var c = 0; c < 12; c++) dset(0, c, "", null);
    dmerge(0, 0, 0, 11); dset(0, 0, TITLE + " · 明细附表", { font: font(16, true), alignment: center() });
    for (c = 0; c < 12; c++) dset(1, c, "", null);
    dmerge(1, 0, 1, 11); dset(1, 0, "盘点基准日：" + baseDate(ctx) + "　|　财务月口径：上月26日—本月25日　|　出表日：" + (ctx.endDate || ""), { font: font(10), alignment: center() });
    // R3 信息四块
    [[0, 2, "油站：" + (m.full || m.short)], [3, 5, "线路：" + (m.line || "")], [6, 8, "盘点日期：____年__月__日"], [9, 11, "共 " + rows.length + " 个 SKU"]].forEach(function (seg) {
      dmerge(2, seg[0], 2, seg[1]);
      dset(2, seg[0], seg[2], { font: font(10), alignment: left(1), border: border() });
    });
    // R4 表头
    DET_HEADERS.forEach(function (h, j) {
      dset(3, j, h, { font: font(10, true, COLORS.white), fill: fill(COLORS.dark), alignment: center(true), border: border() });
    });
    // 数据
    rows.forEach(function (row, i) {
      var r = 4 + i, err = isErr(row, ctx.errFlag);
      var vals = [i + 1, row.cat || "", row.name || "", row.barcode || "", row.spec || "", Number(row.cost) || 0,
        Number(row.theory) || 0, Number(row.sales) || 0, Number(row.actual) || 0,
        row.diff == null ? "" : Number(row.diff), row.diffAmt == null ? "" : Number(row.diffAmt), err ? "有误差" : ""];
      var errFont = err ? font(10, true, COLORS.red) : font(10);
      var errFill = err ? fill(COLORS.redbg) : null;
      for (var j = 0; j < 12; j++) {
        var st = { font: errFont, border: border() };
        if (errFill) st.fill = errFill;
        if ([0, 1, 3, 4].indexOf(j) >= 0) st.alignment = center();
        else if ([2, 11].indexOf(j) >= 0) st.alignment = left(0);
        else st.alignment = right();
        if (j === 5) st.numFmt = "0.00";
        else if ([6, 7, 8, 9].indexOf(j) >= 0) st.numFmt = "0";
        else if (j === 10) st.numFmt = "0.00";
        if (j === 3) { st.alignment = center(); st.numFmt = "@"; }
        if (j === 6 || j === 8) { if (!errFill) st.fill = fill(COLORS.input); }
        if (j === 9 || j === 10) { if (!errFill) st.fill = fill(COLORS.calc); }
        dset(r, j, vals[j], st, typeof vals[j] === "number" ? "n" : "s");
      }
    });
    // 合计行
    dmerge(TOTAL_R, 0, TOTAL_R, 5);
    dset(TOTAL_R, 0, "合计", { font: font(10, true), fill: fill(COLORS.grey), border: border(med, med), alignment: center() });
    for (c = 0; c < 6; c++) if (!dws[XLSX.utils.encode_cell({ r: TOTAL_R, c: c })]) dset(TOTAL_R, c, "", { font: font(10, true), fill: fill(COLORS.grey), border: border(med, med) });
    [[6, s.theory, "0"], [7, s.sales, "0"], [8, s.actual, "0"], [9, s.diff, "0"], [10, s.diffAmt, "0.00"], [11, "", null]].forEach(function (x) {
      dset(TOTAL_R, x[0], x[1], { font: font(10, true), fill: fill(COLORS.grey), border: border(med, med), alignment: right(), numFmt: x[2] }, typeof x[1] === "number" ? "n" : "s");
    });
    dws["!cols"] = [{ wch: 6 }, { wch: 12 }, { wch: 30 }, { wch: 17 }, { wch: 9 }, { wch: 11 }, { wch: 12 }, { wch: 11 }, { wch: 11 }, { wch: 9 }, { wch: 13 }, { wch: 22 }];
    dws["!rows"] = [{ hpt: 30 }, { hpt: 20 }, { hpt: 22 }, { hpt: 32 }];
    dws["!ref"] = "A1:L" + (TOTAL_R + 1);
    // 打印设置（xlsx-js-style 部分支持；openpyxl 可读）
    dws["!pageSetup"] = { orientation: "landscape", paperSize: 9, fitToWidth: 1, fitToHeight: 0 };
    dws["!printOptions"] = { horizontalCentered: false };
    XLSX.utils.book_append_sheet(wb, dws, "盘点明细附表");

    // ── 主表（v5 A1:F17）──
    var ws = {};
    function wset(r, c, v, st, type) { ws[XLSX.utils.encode_cell({ r: r, c: c })] = cell(v, st, type); }
    function wmerge(r1, c1, r2, c2) {
      (ws["!merges"] = ws["!merges"] || []).push({ s: { r: r1, c: c1 }, e: { r: r2, c: c2 } });
      for (var rr = r1; rr <= r2; rr++) for (var cc = c1; cc <= c2; cc++) {
        var key = XLSX.utils.encode_cell({ r: rr, c: cc });
        if (!ws[key]) ws[key] = { t: "s", v: "" };
      }
    }
    for (c = 0; c < 6; c++) wset(0, c, "", null);
    wmerge(0, 0, 0, 5); wset(0, 0, TITLE, { font: font(18, true, COLORS.white), fill: fill(COLORS.navy), alignment: center(), border: border() });
    for (c = 0; c < 6; c++) if (!ws[XLSX.utils.encode_cell({ r: 0, c: c })]) ws[XLSX.utils.encode_cell({ r: 0, c: c })] = { t: "s", v: "", s: { font: font(18, true, COLORS.white), fill: fill(COLORS.navy), border: border() } };
    for (c = 0; c < 6; c++) wset(1, c, "", null);
    wmerge(1, 0, 1, 5); wset(1, 0, "盘点基准日：" + baseDate(ctx) + "　|　财务月口径：上月26日—本月25日", { font: font(11, false, COLORS.navy), fill: fill(COLORS.ltblue), alignment: center(), border: border() });
    for (c = 0; c < 6; c++) if (!ws[XLSX.utils.encode_cell({ r: 1, c: c })]) ws[XLSX.utils.encode_cell({ r: 1, c: c })] = { t: "s", v: "", s: { font: font(11, false, COLORS.navy), fill: fill(COLORS.ltblue), border: border() } };
    // R3/R4 信息
    [[2, "油站：" + (m.full || m.short)], [2, "线路：" + (m.line || "")], [2, "盘点批次：年度全面盘点"],
     [3, "盘点日期：____年__月__日"], [3, "盘点基准日：" + baseDate(ctx)], [3, "明细见：盘点明细附表"]].forEach(function (x, i) {
      var r = x[0], c0 = (i % 3) * 2;
      wmerge(r, c0, r, c0 + 1);
      wset(r, c0, x[1], { font: font(11), alignment: left(1), border: border() });
      var k = XLSX.utils.encode_cell({ r: r, c: c0 + 1 });
      if (!ws[k]) ws[k] = { t: "s", v: "", s: { font: font(11), border: border() } };
    });
    // R6 汇总标题
    for (c = 0; c < 6; c++) wset(5, c, "", null);
    wmerge(5, 0, 5, 5); wset(5, 0, "一、盘点汇总（数据自动引自「盘点明细附表」）", { font: font(12, true, COLORS.navy), fill: fill(COLORS.ltblue), alignment: left(1), border: border(med, thin) });
    for (c = 0; c < 6; c++) if (!ws[XLSX.utils.encode_cell({ r: 5, c: c })]) ws[XLSX.utils.encode_cell({ r: 5, c: c })] = { t: "s", v: "", s: { font: font(12, true, COLORS.navy), fill: fill(COLORS.ltblue), border: border(med, thin) } };
    // R7/R8 汇总 6 项
    for (var rr = 0; rr < 2; rr++) {
      for (var kk = 0; kk < 3; kk++) {
        var it = SUM_ITEMS[rr * 3 + kk], lc = kk * 2, vc = lc + 1, r7 = 6 + rr;
        wset(r7, lc, it[0], { font: font(10, true), fill: fill(COLORS.grey), border: border(), alignment: left(1) });
        wset(r7, vc, Number(s[it[1]]) || 0, { font: font(13, true, COLORS.green), fill: fill(COLORS.white), border: border(), alignment: center(), numFmt: it[2] }, "n");
      }
    }
    // R10 签字标题
    for (c = 0; c < 6; c++) wset(9, c, "", null);
    wmerge(9, 0, 9, 5); wset(9, 0, "二、签字确认", { font: font(12, true, COLORS.navy), fill: fill(COLORS.ltblue), alignment: left(1), border: border(med, thin) });
    for (c = 0; c < 6; c++) if (!ws[XLSX.utils.encode_cell({ r: 9, c: c })]) ws[XLSX.utils.encode_cell({ r: 9, c: c })] = { t: "s", v: "", s: { font: font(12, true, COLORS.navy), fill: fill(COLORS.ltblue), border: border(med, thin) } };
    // R11 签字表头（D:E 合并=签字）
    wmerge(10, 3, 10, 4);
    [["序号", 0], ["环节", 1], ["确认方", 2], ["签字", 3], ["日期", 5]].forEach(function (x) {
      wset(10, x[1], x[0], { font: font(11, true, COLORS.white), fill: fill(COLORS.navy), border: border(), alignment: center() });
    });
    var kDE = XLSX.utils.encode_cell({ r: 10, c: 4 });
    if (!ws[kDE]) ws[kDE] = { t: "s", v: "", s: { font: font(11, true, COLORS.white), fill: fill(COLORS.navy), border: border() } };
    // R12..R17 签字 6 行（斑马纹）
    SIGN.forEach(function (x, i) {
      var r = 11 + i, zf = i % 2 ? fill(COLORS.grey) : fill(COLORS.white);
      wmerge(r, 3, r, 4);
      [[x[0], 0, center()], [x[1], 1, left(1)], [x[2], 2, left(1)], ["", 3, center()], ["____年__月__日", 5, center()]].forEach(function (y) {
        wset(r, y[1], y[0], { font: font(11), fill: zf, border: border(), alignment: y[2] });
      });
      var kk = XLSX.utils.encode_cell({ r: r, c: 4 });
      if (!ws[kk]) ws[kk] = { t: "s", v: "", s: { font: font(11), fill: zf, border: border() } };
    });
    ws["!cols"] = [{ wch: 16 }, { wch: 14 }, { wch: 16 }, { wch: 14 }, { wch: 18 }, { wch: 15 }];
    ws["!rows"] = [{ hpt: 46 }, { hpt: 26 }, { hpt: 28 }, { hpt: 28 }, { hpt: 10 }, { hpt: 30 }, { hpt: 36 }, { hpt: 36 }, { hpt: 10 }, { hpt: 30 }, { hpt: 30 }].concat(SIGN.map(function () { return { hpt: 38 }; }));
    ws["!ref"] = "A1:F17";
    ws["!pageSetup"] = { orientation: "portrait", paperSize: 9, fitToWidth: 1, fitToHeight: 1 };
    ws["!printOptions"] = { horizontalCentered: true };
    // 主表放第一个 sheet
    XLSX.utils.book_append_sheet(wb, ws, "盘点主表");
    // 调整顺序：主表在前
    wb.SheetNames = ["盘点主表", "盘点明细附表"];
    wb.Sheets = { "盘点主表": ws, "盘点明细附表": dws };
    return wb;
  }

  root.PDTemplate = {
    TITLE: TITLE, COLORS: COLORS, SIGN: SIGN, DET_HEADERS: DET_HEADERS, SUM_ITEMS: SUM_ITEMS,
    buildPrintHTML: buildPrintHTML, buildWorkbook: buildWorkbook,
    esc: esc, fmt: fmt, isErr: isErr
  };
})(typeof window !== "undefined" ? window : this);
